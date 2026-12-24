from __future__ import annotations

import argparse
import sys
from pathlib import Path

from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from .config import load_company_config
from .date_audit import print_date_audit_tables
from .ebeyan_export import EbeyanExportResult, export_ebeyan_templates
from .engine import compute_declarations
from .models import d, fmt_tr, slugify_name
from .parsers import classify_and_parse_excels, parse_all_zips_auto, parse_previous_kdv_pdf
from .reporters import build_excel, build_pdf
from .sap_kdv2 import build_sap_kdv2_excel, collect_kdv2_xmls, detect_sap_fbl3n, parse_sap_fbl3n, reconcile_sap_kdv2


def _warning_style(text: str) -> str:
    if text.startswith("BİLGİ"):
        return "green" if "Tam Mutabakat" in text else "dim cyan"
    if "KRİTİK" in text or text.startswith("ALARM") or "XML Mutabakat Farkı" in text or "TUTAR FARKI" in text:
        return "red"
    return "yellow"


def _print_warnings(console: Console, warnings: list[str]) -> None:
    if not warnings:
        return
    console.print("\n[dim]DENETİM BİLGİ VE UYARI SATIRLARI[/dim]")
    for w in warnings:
        style = _warning_style(w)
        console.print(f"[{style}]• {w}[/{style}]")


def _run_sap_kdv2(
    work_dir: Path,
    sap_xlsx: Path,
    args: argparse.Namespace,
    console: Console,
    luca_info: tuple[Path, str] | None = None,
) -> None:
    sap_data = parse_sap_fbl3n(sap_xlsx, explicit_account=args.sap_hesap)
    donem = args.donem.strip() or sap_data["period"]
    xml_invoices, xml_company, xml_vkn, xml_warnings = collect_kdv2_xmls(work_dir, donem=donem)
    sirket = args.sirket.strip() or xml_company or "SAP_FIRMA"
    if not donem:
        donem = xml_invoices[0]["issue_date"][:7] if xml_invoices else "DONEM"

    res = reconcile_sap_kdv2(
        sirket=sirket,
        donem=donem,
        xml_invoices=xml_invoices,
        sap_data=sap_data,
        base_warnings=xml_warnings,
        use_utc=args.utc,
        vkn=xml_vkn,
    )

    slug = slugify_name(sirket, vkn=xml_vkn)
    _finalize_luca_kdv_output(luca_info, work_dir, slug, console)
    out_xlsx = work_dir / f"{slug}_{donem}_SAP_KDV2_Taslak.xlsx"
    build_sap_kdv2_excel(res, out_xlsx)

    tbl = Table(
        title=f"SAP KDV-2 MUTABAKAT ÖZETİ — {res['sirket_unvan_vkn']} ({donem})",
        show_header=True,
        header_style="bold cyan",
    )
    tbl.add_column("Kalem", style="bold")
    tbl.add_column("Tutar (TL)", justify="right")
    tbl.add_row("Kısmi Tevkifat (GİB XML — Altın Kaynak)", fmt_tr(res["xml_kismi_toplam"]))
    tbl.add_row("Yurtdışı / XML-Dışı (SAP FBL3N)", fmt_tr(res["sap_xml_disi_toplam"]))
    tbl.add_row("TOPLAM BEYAN EDİLECEK KDV-2", fmt_tr(res["beyan_toplam"]))
    tbl.add_row("SAP FBL3N Net Bakiye", fmt_tr(res["sap_net_toplam"]))
    tbl.add_row("Beyan – SAP Farkı", fmt_tr(res["net_fark"]))
    tbl.add_row("Önceki Dönem Ödemesi (B1)", fmt_tr(res["payment_total"]))
    console.print()
    console.print(tbl)
    _print_warnings(console, res["warnings"])

    print_date_audit_tables(console, res["fatura_tarih_kontrol"], use_utc=args.utc)
    console.print(f"\n[green]✓ Üretildi (SAP KDV-2 Modu):[/green] {out_xlsx.name}")


def _finalize_luca_kdv_output(
    luca_info: tuple[Path, str] | None,
    work_dir: Path,
    slug: str,
    console: Console,
) -> None:
    if luca_info is None:
        return
    cur_path, ym_slug = luca_info
    target_path = work_dir / f"{slug}_KDV_Kontrol_{ym_slug}.xlsx"
    if cur_path != target_path and cur_path.exists():
        cur_path.replace(target_path)
        console.print(f"[cyan]• Luca KDV Kontrol yeniden adlandırıldı:[/cyan] {target_path.name}")


def _run_auto_luca_muavin(
    work_dir: Path,
    ws_files,
    donem_override: str,
    console: Console,
    sirket_override: str = "",
) -> tuple[Path, str] | None:
    from luca_muavin import analyze_kdv, parse_ledger, parse_mizan
    from luca_muavin.excel import export_kdv_workbook

    ledger_path = ws_files.muavin or ws_files.yevmiye
    if ledger_path is None:
        return None
    doc = parse_ledger(ledger_path)
    mizan_doc = parse_mizan(ws_files.mizan) if ws_files.mizan else None
    month = donem_override.strip() or None
    analysis = analyze_kdv(doc, month=month, mizan=mizan_doc)
    ym_slug = analysis.selected_month.replace("-", "_")
    raw_company = (
        sirket_override.strip() or analysis.company or (mizan_doc.company if mizan_doc else "") or work_dir.name
    )
    slug = slugify_name(raw_company)
    out_path = work_dir / f"{slug}_KDV_Kontrol_{ym_slug}.xlsx"
    export_kdv_workbook(analysis, out_path)
    console.print(f"[bold green]✓ Üretildi (Luca KDV Kontrol):[/bold green] {out_path.name}")
    return out_path, ym_slug


def _handle_auto_mode(
    work_dir: Path, args: argparse.Namespace, console: Console
) -> tuple[bool, tuple[Path, str] | None]:
    """--auto akışını yürütür. Normal kdv-taslak akışına devam edilecekse (True, luca_info) döner."""
    from .auto_discover import discover_workspace

    ws_files = discover_workspace(work_dir)
    console.print(
        f"[cyan]Otomatik tarama ({work_dir.name}):[/cyan] "
        f"Mizan={ws_files.mizan.name if ws_files.mizan else '-'} | "
        f"Muavin={ws_files.muavin.name if ws_files.muavin else '-'} | "
        f"YD={ws_files.yevmiye.name if ws_files.yevmiye else '-'} | "
        f"XML/ZIP={'VAR' if ws_files.has_xml else 'YOK'}"
    )
    luca_info = _run_auto_luca_muavin(work_dir, ws_files, args.donem, console, sirket_override=args.sirket)
    if not ws_files.has_xml:
        console.print("[cyan]• Klasörde .xml/.zip yok; yalnızca Luca KDV Kontrol üretildi.[/cyan]")
        return False, luca_info
    if not args.luca_defter.strip():
        defter = ws_files.yevmiye or ws_files.muavin
        if defter is not None:
            args.luca_defter = str(defter)
    if not args.luca_mizan.strip() and ws_files.mizan is not None:
        args.luca_mizan = str(ws_files.mizan)
    return True, luca_info


def _print_ebeyan_summary(console: Console, res: EbeyanExportResult) -> None:
    if res.generated:
        console.print(f"\n[green]✓ e-Beyan Şablonları ({res.output_dir.name}/):[/green]")
        for _, out_path, row_count in res.generated:
            console.print(f"  [green]• {out_path.name}[/green] ({row_count} satır)")
    else:
        console.print("\n[dim]• e-Beyan Şablonları: Veri içeren şablon bulunamadı.[/dim]")
    if res.skipped:
        skipped_str = ", ".join(f"{key} ({reason})" for key, reason in res.skipped)
        console.print(f"[dim]  Atlanan: {skipped_str}[/dim]")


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
    parser.add_argument("--sap-hesap", default="", help="SAP FBL3N KDV-2 Alternative Account No. override")
    parser.add_argument(
        "--utc",
        action="store_true",
        help="SigningTime değerini Europe/Istanbul (UTC+3) yerine UTC olarak gösterir",
    )
    parser.add_argument(
        "--luca-defter",
        default="",
        help="Opsiyonel Luca Full Muavin veya Yevmiye Defteri (.xlsx) — Luca_Mutabakat sekmesi için",
    )
    parser.add_argument(
        "--luca-mizan",
        default="",
        help="Opsiyonel Luca Kümülatif Mizan (.xlsx) — 190 devir ve K6 mutabakatı için",
    )
    parser.add_argument(
        "--auto",
        action="store_true",
        help="Klasördeki Mizan, Muavin, YD ve XML/ZIP dosyalarını otomatik tanıyıp tüm çıktıları üretir",
    )
    args = parser.parse_args()

    console = Console()
    work_dir = Path(args.dir).resolve()

    try:
        luca_info: tuple[Path, str] | None = None
        if args.auto:
            should_continue, luca_info = _handle_auto_mode(work_dir, args, console)
            if not should_continue:
                return

        sap_xlsx = detect_sap_fbl3n(work_dir)
        if sap_xlsx is not None:
            _run_sap_kdv2(work_dir, sap_xlsx, args, console, luca_info=luca_info)
            return

        pdf_fname, prev_devir, pdf_vkn, pdf_title, pdf_period = parse_previous_kdv_pdf(work_dir, args.sifir_devir)
        mizan, muavin, excel_title, excel_period, excel_notes = classify_and_parse_excels(work_dir)
        sirket = args.sirket.strip() or pdf_title or excel_title or "ŞİRKET"
        donem = args.donem.strip() or excel_period or pdf_period
        if not donem:
            raise RuntimeError("Beyanname dönemi (YYYY-AA) otomatik belirlenemedi; --donem YYYY-AA belirtin.")

        chart_cfg = load_company_config(vkn=pdf_vkn, work_dir=work_dir)
        invoices, xml_vkn, xml_title, zip_period, hard_errors, zip_notes = parse_all_zips_auto(work_dir, pdf_vkn, donem)
        if not args.sirket.strip() and xml_title and len(xml_title) > len(sirket):
            sirket = xml_title

        vkn = xml_vkn or pdf_vkn
        pos_override = d(args.pos, "--pos") if args.pos.strip() else None
        base_warnings = [*excel_notes, *hard_errors, *zip_notes]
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
            use_utc=args.utc,
            vkn=vkn,
        )

        slug = slugify_name(sirket, vkn=vkn)
        _finalize_luca_kdv_output(luca_info, work_dir, slug, console)
        if args.luca_defter.strip():
            from .luca_reconcile import reconcile_with_luca

            mizan_arg = Path(args.luca_mizan).resolve() if args.luca_mizan.strip() else None
            rec_res = reconcile_with_luca(
                invoices=invoices,
                luca_defter_path=Path(args.luca_defter).resolve(),
                luca_mizan_path=mizan_arg,
                month=donem,
            )
            data["luca_reconcile"] = rec_res
            if mizan_arg is not None and abs(prev_devir - rec_res.devir_190) > d("0.01"):
                fark_190 = prev_devir - rec_res.devir_190
                data["audit_warnings"].append(
                    f"ALARM (190 Devir Farkı): Beyanname PDF Devir ({fmt_tr(prev_devir)} TL) != "
                    f"Luca Mizan 190 ({fmt_tr(rec_res.devir_190)} TL) | Fark: {fmt_tr(fark_190)} TL"
                )
        out_xlsx = work_dir / f"{slug}_{donem}_KDV1_KDV2_Taslak.xlsx"
        out_pdf = work_dir / f"{slug}_{donem}_KDV1_KDV2_Taslak.pdf"
        ebeyan_dir = work_dir / f"{slug}_{donem}_ebeyan"
        build_excel(data, out_xlsx)
        build_pdf(data, out_pdf)
        ebeyan_res = export_ebeyan_templates(data, ebeyan_dir)
        data["audit_warnings"].extend(ebeyan_res.warnings)

        tbl = Table(
            title=f"KDV DENETİM ÖZETİ — {data['sirket_unvan_vkn']} ({donem})",
            show_header=True,
            header_style="bold cyan",
        )
        tbl.add_column("Kalem", style="bold")
        tbl.add_column("Tutar (TL)", justify="right")
        tbl.add_row("Toplam Hesaplanan KDV (391)", fmt_tr(data["toplam_hesaplanan_kdv"]))
        tbl.add_row("Önceki Dönem Devir (PDF)", fmt_tr(data["prev_devir"]))
        tbl.add_row("Bu Dönem İndirilecek KDV (191)", fmt_tr(data["ind_108"] + data["ind_109"] + data["ind_103"]))
        tbl.add_row("Ödenecek KDV (KDV-1)", fmt_tr(data["odenecek_kdv"]))
        tbl.add_row("Sonraki Döneme Devreden KDV", fmt_tr(data["sonraki_devreden_kdv"]))
        tbl.add_row("KDV-2 Ödenecek (360.02)", fmt_tr(data["kdv2_odenecek"]))
        if "YOKTUR" in data["denetim_hukmu"]:
            panel_style = "green"
        elif "TESPİT EDİLDİ" in data["denetim_hukmu"]:
            panel_style = "red"
        else:
            panel_style = "yellow"
        console.print()
        console.print(tbl)
        console.print()
        console.print(
            Panel(
                data["denetim_hukmu"],
                title="NİHAİ DENETİM KARARI",
                border_style=panel_style,
                padding=(0, 1),
            )
        )

        _print_warnings(console, data["audit_warnings"])

        print_date_audit_tables(console, data["fatura_tarih_kontrol"], use_utc=args.utc)
        console.print(f"\n[green]✓ Üretildi:[/green] {out_xlsx.name} | {out_pdf.name}")
        _print_ebeyan_summary(console, ebeyan_res)
    except Exception as exc:
        console.print(f"[bold red]İŞLEM DURDURULDU:[/bold red] {exc}")
        sys.exit(1)


if __name__ == "__main__":
    main()
