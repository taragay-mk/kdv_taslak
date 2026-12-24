from __future__ import annotations

import datetime as dt
import io
import re
import warnings
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl
from pypdf import PdfReader

from .config import MAX_TOTAL_ZIP_BYTES, MAX_XML_BYTES
from .config import UBL_NS as NS
from .models import (
    InvoiceItem,
    MizanRow,
    MuavinRow,
    TaxLine,
    d,
    parse_excel_date,
    parse_xml_decimal,
    tr_lower,
)

_SKIP_MUAVIN_ALWAYS = (
    "nakli yekün",
    "nakli yekun",
    "genel toplam",
    "kdv tahakkuk",
    "kdv mahsub",
)
_OPENING_CLOSING_TYPES = {"açılış", "acilis", "kapanış", "kapanis", "devir"}


def _select_kdv_pdf(work_dir: Path) -> tuple[Path | None, str]:
    pdfs = [p for p in sorted(work_dir.glob("*.[pP][dD][fF]")) if "Taslak" not in p.name]
    if not pdfs:
        return None, ""
    for p in pdfs:
        reader = PdfReader(str(p))
        txt = "\n".join(page.extract_text() or "" for page in reader.pages)
        if re.search(r"KATMA\s+DE[ĞG]ER\s+VERG[İI]S[İI]\s+BEYANNAMES[İI]", txt, re.I):
            return p, txt
    if len(pdfs) == 1:
        reader = PdfReader(str(pdfs[0]))
        return pdfs[0], "\n".join(page.extract_text() or "" for page in reader.pages)
    raise RuntimeError("Klasörde birden fazla PDF var ve hiçbiri KDV Beyannamesi olarak doğrulanamadı.")


def _extract_devir_from_pdf(full_text: str, pdf_name: str, allow_zero_devir: bool) -> Decimal:
    patterns = (
        r"Sonraki\s+D[öo]neme\s+Devreden\s+(?:Katma\s+De[ğg]er\s+Vergisi|KDV)\s+(\d{1,3}(?:\.\d{3})*,\d{2})",
        r"Sonraki\s+D[öo]neme\s+Devreden[\s\S]{0,40}?(?:KDV|Vergisi)[\s\S]{0,20}?(\d{1,3}(?:\.\d{3})*,\d{2})",
    )
    for pat in patterns:
        matches = re.findall(pat, full_text, flags=re.IGNORECASE)
        if matches:
            return d(matches[-1], f"{pdf_name}:devir")
    odenecek_pat = r"[ÖO]denmesi\s+Gereken\s+(?:Katma\s+De[ğg]er\s+Vergisi|KDV)[^\d\n]*[1-9]\d*(?:\.\d{3})*,\d{2}"
    if re.search(odenecek_pat, full_text, re.I) or allow_zero_devir:
        return Decimal("0.00")
    raise RuntimeError(f"{pdf_name} içinde Sonraki Döneme Devreden KDV tutarı okunamadı.")


def _extract_pdf_period(full_text: str, pdf_name: str) -> str:
    period_ctx = re.search(r"(?:Vergilendirme\s+D[öo]nemi|D[öo]nemi)[^\n]{0,40}", full_text, re.I)
    if period_ctx:
        seg = period_ctx.group(0)
        ym = re.search(r"(20\d{2})\s*[/\-]\s*(0[1-9]|1[0-2])", seg)
        if ym:
            return f"{ym.group(1)}-{ym.group(2)}"
        my = re.search(r"(0[1-9]|1[0-2])\s*[/\-]\s*(20\d{2})", seg)
        if my:
            return f"{my.group(2)}-{my.group(1)}"
    fn_ym = re.search(r"(20\d{2})(0[1-9]|1[0-2])", pdf_name)
    return f"{fn_ym.group(1)}-{fn_ym.group(2)}" if fn_ym else ""


def parse_previous_kdv_pdf(work_dir: Path, allow_zero_devir: bool) -> tuple[str, Decimal, str, str, str]:
    selected_pdf, full_text = _select_kdv_pdf(work_dir)
    if selected_pdf is None:
        if allow_zero_devir:
            return "Yok (İzinli 0,00)", Decimal("0.00"), "", "", ""
        raise RuntimeError(
            "Klasörde önceki aya ait onaylı KDV-1 beyanname PDF'i bulunamadı! (--allow-zero-devir verilmedi)"
        )
    devir_val = _extract_devir_from_pdf(full_text, selected_pdf.name, allow_zero_devir)
    vkn_match = re.search(r"(?:Vergi\s+Kimlik\s+(?:Numaras[ıi]|No)|VKN|TCKN)\s*[:\-]?\s*(\d{10,11})", full_text, re.I)
    unvan_match = re.search(
        r"(?:Ad[ıi]\s+Soyad[ıi]\s*/\s*[ÜU]nvan[ıi]|Soyad[ıi]\s*\([ÜU]nvan[ıi]\)|[ÜU]nvan[ıi])\s*[:\-]?\s*([^\n]+)",
        full_text,
        re.I,
    )
    pdf_vkn = vkn_match.group(1) if vkn_match else ""
    pdf_unvan = unvan_match.group(1).strip() if unvan_match else ""
    pdf_period = _extract_pdf_period(full_text, selected_pdf.name)
    return selected_pdf.name, devir_val, pdf_vkn, pdf_unvan, pdf_period


def _detect_excel_kind(wb: openpyxl.Workbook, fname: str) -> str:
    fname_low = tr_lower(fname)
    has_mizan_kw = "mizan" in fname_low
    has_muavin_kw = any(k in fname_low for k in ("muavin", "kebir", "defter"))
    if has_mizan_kw and not has_muavin_kw:
        return "mizan"
    if has_muavin_kw and not has_mizan_kw:
        return "muavin"

    sample_text = ""
    for ws in wb.worksheets[:1]:
        for row in list(ws.iter_rows(values_only=True))[:25]:
            sample_text += " ".join(str(c) for c in row if c is not None) + "\n"
    s_low = tr_lower(sample_text)
    if "borç bakiye" in s_low or "alacak bakiye" in s_low or "mizan" in s_low:
        return "mizan"
    if "yevmiye" in s_low:
        return "yevmiye"
    if any(k in s_low for k in ("muavin", "kebir", "fiş no")):
        return "muavin"
    raise RuntimeError(f"Excel dosyasının türü (Mizan veya Muavin) belirlenemedi: {fname}")


def _extract_excel_metadata(
    wb: openpyxl.Workbook, file_kind: str, detected_title: str, detected_period: str
) -> tuple[str, str, str]:
    cumulative_err = ""
    date_range_pat = r"(\d{2})[\./-](\d{2})[\./-](20\d{2})\s*[-–]\s*(\d{2})[\./-](\d{2})[\./-](20\d{2})"
    titled_range_pat = rf"(?:Tarih\s+Aral[ıi][ğg][ıi]\s*[:\-]?\s*){date_range_pat}"

    for ws in wb.worksheets[:1]:
        for row in list(ws.iter_rows(values_only=True))[:12]:
            line = " ".join(str(c).strip() for c in row if c is not None)
            if not detected_title and re.search(r"(LTD|A\.Ş|A\.S|ŞTİ|STI|SAN\.|TİC\.)", line, re.I):
                detected_title = re.sub(r"\s+", " ", line).strip()
            p_match = re.search(titled_range_pat, line, re.I)
            if not p_match and "dönem" not in tr_lower(line) and "donem" not in tr_lower(line):
                p_match = re.search(date_range_pat, line)
            if not p_match:
                continue
            d1, m1, y1, d2, m2, y2 = p_match.groups()
            if file_kind == "mizan" and (y1 != y2 or m1 != m2 or d1 != "01"):
                cumulative_err = f"Mizan aylık (ay içi) değil! Tespit edilen aralık: {d1}.{m1}.{y1} - {d2}.{m2}.{y2}."
                if not detected_period:
                    detected_period = f"{y2}-{m2}"
                continue
            if file_kind == "mizan" or (not detected_period and y1 == y2 and m1 == m2):
                detected_period = f"{y2}-{m2}"
    return detected_title, detected_period, cumulative_err


def _update_mizan_col_map(row_strs: list[str], col_map: dict[str, int]) -> None:
    for idx, s in enumerate(row_strs):
        if "hesap" in s and "kod" in s and "code" not in col_map:
            col_map["code"] = idx
        elif "hesap" in s and ("ad" in s or "ismi" in s) and "name" not in col_map:
            col_map["name"] = idx
        elif ("borç" in s or "borc" in s) and "bakiye" in s and "bb" not in col_map:
            col_map["bb"] = idx
        elif "alacak" in s and "bakiye" in s and "ab" not in col_map:
            col_map["ab"] = idx
        elif ("borç" in s or "borc" in s) and "bakiye" not in s and "borc" not in col_map:
            col_map["borc"] = idx
        elif "alacak" in s and "bakiye" not in s and "alacak" not in col_map:
            col_map["alacak"] = idx


def _parse_mizan_amounts(
    row: tuple, col_map: dict[str, int], name_idx: int, ctx: str
) -> tuple[Decimal, Decimal, Decimal, Decimal] | None:
    if "borc" in col_map and "alacak" in col_map:
        borc = d(row[col_map["borc"]], f"{ctx}:Borc") if col_map["borc"] < len(row) else Decimal("0.00")
        alacak = d(row[col_map["alacak"]], f"{ctx}:Alacak") if col_map["alacak"] < len(row) else Decimal("0.00")
        bb = (
            d(row[col_map["bb"]], f"{ctx}:BB")
            if "bb" in col_map and col_map["bb"] < len(row)
            else max(Decimal("0.00"), borc - alacak)
        )
        ab = (
            d(row[col_map["ab"]], f"{ctx}:AB")
            if "ab" in col_map and col_map["ab"] < len(row)
            else max(Decimal("0.00"), alacak - borc)
        )
        return borc, alacak, bb, ab

    nums = [
        d(v, ctx) if v is not None else Decimal("0.00")
        for v in row[name_idx + 1 :]
        if v is None or isinstance(v, (int, float, Decimal)) or re.match(r"^[\(\-\d\.,\)]+$", str(v).strip())
    ]
    if len(nums) < 2:
        return None
    borc, alacak = nums[0], nums[1]
    bb = nums[2] if len(nums) >= 4 else max(Decimal("0.00"), borc - alacak)
    ab = nums[3] if len(nums) >= 4 else max(Decimal("0.00"), alacak - borc)
    return borc, alacak, bb, ab


def _parse_mizan_sheet(ws, fname: str, mizan: dict[str, MizanRow]) -> None:
    col_map: dict[str, int] = {}
    for r_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
        row_strs = [tr_lower(str(c).strip()) if c is not None else "" for c in row]
        if any("borç" in s or "borc" in s for s in row_strs) and any("alacak" in s for s in row_strs):
            _update_mizan_col_map(row_strs, col_map)
            continue
        code_idx = col_map.get("code", 0)
        if code_idx >= len(row) or row[code_idx] is None:
            continue
        code_cand = str(row[code_idx]).strip()
        if not re.match(r"^\d{3}(\.\d+)*$", code_cand):
            continue
        if code_cand in mizan:
            raise RuntimeError(
                f"Mizanda yinelenen hesap kodu tespit edildi ({fname} / {ws.title} satır {r_num}): {code_cand}"
            )
        name_idx = col_map.get("name", code_idx + 1)
        name = str(row[name_idx]).strip() if name_idx < len(row) and row[name_idx] is not None else ""
        amounts = _parse_mizan_amounts(row, col_map, name_idx, f"{fname}:R{r_num}")
        if amounts is not None:
            mizan[code_cand] = MizanRow(code_cand, name, *amounts)


def _update_muavin_col_map(row_low: list[str], m_cols: dict[str, int]) -> None:
    m_cols.clear()
    for idx, s in enumerate(row_low):
        if "tarih" in s and "date" not in m_cols:
            m_cols["date"] = idx
        elif ("tip" in s or "tür" in s or "tur" in s) and "type" not in m_cols:
            m_cols["type"] = idx
        elif ("belge" in s or "evrak" in s or "fatura" in s) and "no" in s and "doc" not in m_cols:
            m_cols["doc"] = idx
        elif ("açıklama" in s or "aciklama" in s) and "desc" not in m_cols:
            m_cols["desc"] = idx
        elif ("borç" in s or "borc" in s) and "bakiye" not in s and "borc" not in m_cols:
            m_cols["borc"] = idx
        elif "alacak" in s and "bakiye" not in s and "alacak" not in m_cols:
            m_cols["alacak"] = idx


def _parse_muavin_amounts(row: tuple, m_cols: dict[str, int]) -> tuple[Decimal, Decimal]:
    borc_val, alacak_val = Decimal("0.00"), Decimal("0.00")
    if "borc" in m_cols and "alacak" in m_cols:
        if m_cols["borc"] < len(row) and row[m_cols["borc"]] is not None:
            borc_val = d(row[m_cols["borc"]])
        if m_cols["alacak"] < len(row) and row[m_cols["alacak"]] is not None:
            alacak_val = d(row[m_cols["alacak"]])
        return borc_val, alacak_val

    money_nums = [
        d(v)
        for v in row
        if isinstance(v, (float, Decimal))
        or (isinstance(v, str) and "," in v and re.match(r"^[\(\-\d\.,\)]+$", v.strip()))
    ]
    if len(money_nums) >= 2:
        return money_nums[0], money_nums[1]
    if len(money_nums) == 1:
        return money_nums[0], Decimal("0.00")
    return borc_val, alacak_val


def _extract_muavin_account_header(row: tuple) -> tuple[str, str] | None:
    has_currency_col = len(row) > 4 and str(row[4] or "").strip().upper() in ("TL", "TRY", "USD", "EUR", "GBP")
    for fc in [str(v).strip() for v in row if v is not None][:4]:
        dotted = re.match(r"^(\d{3}(?:\.\d+)+)(?:\s*-\s*|\s+|$)(.*)$", fc)
        if dotted:
            return dotted.group(1), dotted.group(2).strip(" -")
        if has_currency_col:
            plain = re.match(r"^(\d{3}(?:\.\d+)*)(?:\s*-\s*|\s+|$)(.*)$", fc)
            if plain:
                return plain.group(1), plain.group(2).strip(" -")
    return None


def _is_skipped_muavin_row(desc_low: str, tip_low: str, has_doc_no: bool) -> bool:
    if any(k in desc_low for k in _SKIP_MUAVIN_ALWAYS):
        return True
    if not has_doc_no:
        if tip_low in _OPENING_CLOSING_TYPES:
            return True
        if re.search(r"\b(?:açılış|acilis|kapanış|kapanis)\b|(?:dönem\s+başı|devir\s+fişi|devir\s+fisi)", desc_low):
            return True
    return False


def _parse_muavin_sheet(ws, detected_period: str, muavin: list[MuavinRow]) -> None:
    current_acc = ""
    current_acc_name = ""
    m_cols: dict[str, int] = {}
    for row in ws.iter_rows(values_only=True):
        row_low = [tr_lower(str(c).strip()) if c is not None else "" for c in row]
        if (
            any("tarih" in s for s in row_low)
            and any("borç" in s or "borc" in s for s in row_low)
            and any("alacak" in s for s in row_low)
        ):
            _update_muavin_col_map(row_low, m_cols)
            continue

        row_dates = [parse_excel_date(v) for v in row]
        valid_dates = [dt_s for dt_s in row_dates if dt_s]
        if not valid_dates:
            hdr = _extract_muavin_account_header(row)
            if hdr is not None:
                current_acc, current_acc_name = hdr
            continue

        if not current_acc or not current_acc.startswith(("190", "191", "391", "360")):
            continue
        d_idx = m_cols.get("date", -1)
        row_date = row_dates[d_idx] if 0 <= d_idx < len(row_dates) and row_dates[d_idx] else valid_dates[0]
        if detected_period and not row_date.startswith(detected_period):
            continue

        cells = [str(v).strip() for v in row if v is not None and not isinstance(v, (dt.datetime, dt.date))]
        desc = " ".join(cells)
        doc_idx = m_cols.get("doc", -1)
        raw_doc = str(row[doc_idx]).strip() if 0 <= doc_idx < len(row) and row[doc_idx] is not None else ""
        doc_match = re.search(r"(?<![A-Z0-9])[A-Z0-9]{3}20[0-9]{2}[0-9]{9}(?![A-Z0-9])", f"{raw_doc} {desc}")
        doc_no = doc_match.group(0) if doc_match else ""

        tip_idx = m_cols.get("type", 1)
        tip_low = tr_lower(str(row[tip_idx]).strip()) if 0 <= tip_idx < len(row) and row[tip_idx] is not None else ""
        if _is_skipped_muavin_row(tr_lower(desc), tip_low, bool(doc_no)):
            continue

        borc_val, alacak_val = _parse_muavin_amounts(row, m_cols)
        net = alacak_val - borc_val if current_acc.startswith("391") else borc_val - alacak_val
        row_amt = net.quantize(Decimal("0.01"))
        if row_amt == Decimal("0.00"):
            continue

        desc_idx = m_cols.get("desc", -1)
        desc_txt = str(row[desc_idx]).strip() if 0 <= desc_idx < len(row) and row[desc_idx] is not None else desc
        muavin.append(MuavinRow(current_acc, doc_no, row_amt, not bool(doc_no), desc_txt[:80], current_acc_name))


def _build_monthly_mizan_from_ledger(ledger_path: Path, period: str) -> dict[str, MizanRow]:
    from luca_muavin import parse_ledger

    doc = parse_ledger(ledger_path)
    agg: dict[str, tuple[str, Decimal, Decimal]] = {}
    for row in doc.rows:
        if period and row.date.strftime("%Y-%m") != period:
            continue
        b = Decimal(str(round(row.borc, 2)))
        a = Decimal(str(round(row.alacak, 2)))
        if row.code in agg:
            name, pb, pa = agg[row.code]
            agg[row.code] = (name or row.name, pb + b, pa + a)
        else:
            agg[row.code] = (row.name, b, a)

    out: dict[str, MizanRow] = {}
    for code, (name, b, a) in agg.items():
        diff = b - a
        out[code] = MizanRow(
            code=code,
            name=name,
            borc=b,
            alacak=a,
            borc_bakiye=diff if diff > 0 else Decimal("0.00"),
            alacak_bakiye=-diff if diff < 0 else Decimal("0.00"),
        )
    return out


def classify_and_parse_excels(work_dir: Path) -> tuple[dict[str, MizanRow], list[MuavinRow], str, str, list[str]]:
    excels = [
        p
        for p in sorted(work_dir.glob("*.[xX][lL][sS][xX]"))
        if "Taslak" not in p.name
        and "KDV_Kontrol" not in p.name
        and not p.name.startswith("Fatura_Ozet_Raporu_")
        and not p.name.startswith("~$")
    ]
    ordered_excels = sorted(excels, key=lambda p: 0 if "mizan" in tr_lower(p.name) else 1)
    mizan: dict[str, MizanRow] = {}
    muavin: list[MuavinRow] = []
    detected_title = ""
    detected_period = ""
    audit_notes: list[str] = []
    cumulative_mizan_err = ""
    ledger_fallback_path: Path | None = None

    for f in ordered_excels:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(f, data_only=True)
        file_kind = _detect_excel_kind(wb, f.name)
        detected_title, detected_period, cum_err = _extract_excel_metadata(
            wb, file_kind, detected_title, detected_period
        )
        if file_kind == "yevmiye":
            if ledger_fallback_path is None:
                ledger_fallback_path = f
            continue
        if file_kind == "mizan" and cum_err:
            cumulative_mizan_err = cum_err
            continue
        if file_kind == "muavin":
            ledger_fallback_path = f
        for ws in wb.worksheets:
            if file_kind == "mizan":
                _parse_mizan_sheet(ws, f.name, mizan)
            else:
                _parse_muavin_sheet(ws, detected_period, muavin)

    if not mizan and cumulative_mizan_err:
        if ledger_fallback_path is not None:
            mizan = _build_monthly_mizan_from_ledger(ledger_fallback_path, detected_period)
            audit_notes.append(
                "BİLGİ: Kümülatif mizan tespit edildi; aylık hesap toplamları "
                f"{ledger_fallback_path.name} üzerinden türetildi."
            )
        else:
            raise RuntimeError(cumulative_mizan_err)

    if not mizan:
        raise RuntimeError("Klasörde geçerli bir mizan tablosu bulunamadı.")
    return mizan, muavin, detected_title, detected_period, audit_notes


def _extract_exchange_rate(root: ET.Element, fid: str, currency: str) -> tuple[Decimal | None, str | None]:
    if currency == "TRY":
        return Decimal("1.00"), None
    rate_el = root.find("cac:PricingExchangeRate", NS) or root.find("cac:TaxExchangeRate", NS)
    if rate_el is None:
        return None, f"Dövizli faturada ({fid} - {currency}) kur bilgisi bulunamadı!"
    target_curr = (rate_el.findtext("cbc:TargetCurrencyCode", "TRY", NS) or "TRY").strip().upper()
    if target_curr != "TRY":
        return None, f"Dövizli faturada ({fid}) hedef para birimi TRY değil ({target_curr})!"
    rate_txt = (rate_el.findtext("cbc:CalculationRate", "", NS) or "").strip()
    if not rate_txt:
        return None, f"Dövizli faturada ({fid}) CalculationRate boş!"
    return parse_xml_decimal(rate_txt, f"{fid}:CalculationRate"), None


def _extract_party_info(root: ET.Element, party_tag: str, include_person: bool = False) -> tuple[str, str]:
    vkn = ""
    for id_el in root.findall(f"{party_tag}//cac:PartyIdentification/cbc:ID", NS):
        if id_el.attrib.get("schemeID") in ("VKN", "TCKN", None):
            vkn = (id_el.text or "").strip()
            break
    name = (root.findtext(f"{party_tag}//cac:PartyName/cbc:Name", "", NS) or "").strip() or (
        root.findtext(f"{party_tag}//cac:PartyLegalEntity/cbc:RegistrationName", "", NS) or ""
    ).strip()
    if not name and include_person:
        first = (root.findtext(f"{party_tag}//cac:Person/cbc:FirstName", "", NS) or "").strip()
        last = (root.findtext(f"{party_tag}//cac:Person/cbc:FamilyName", "", NS) or "").strip()
        name = " ".join(x for x in (first, last) if x)
    return vkn, name


def _smart_to_try(
    el: ET.Element | None, ctx_name: str, currency: str, ex_rate: Decimal, expected_try_ref: Decimal | None = None
) -> Decimal:
    if el is None:
        return Decimal("0.00")
    val = parse_xml_decimal(el.text, ctx_name)
    if currency == "TRY" or ex_rate == Decimal("1.00"):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if (el.attrib.get("currencyID") or "").strip().upper() == "TRY":
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if expected_try_ref is not None and abs(val - expected_try_ref) <= Decimal("0.10"):
        return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return (val * ex_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _extract_kdv_and_withholding(
    root: ET.Element, fid: str, currency: str, ex_rate: Decimal, matrah_try: Decimal
) -> tuple[list[TaxLine], Decimal, Decimal, str, Decimal]:
    subtotals = [
        ts
        for ts in root.findall("cac:TaxTotal/cac:TaxSubtotal", NS)
        if (ts.findtext("cac:TaxCategory/cac:TaxScheme/cbc:TaxTypeCode", "", NS) or "").strip() in ("0015", "")
    ]
    kdv_lines: list[TaxLine] = []
    kdv_total_try = Decimal("0.00")
    for ts in subtotals:
        pct = parse_xml_decimal(ts.findtext("cbc:Percent", "0", NS), f"{fid}:Percent")
        ref_taxable = matrah_try if len(subtotals) == 1 else None
        sub_taxable = _smart_to_try(
            ts.find("cbc:TaxableAmount", NS), f"{fid}:TaxableAmount", currency, ex_rate, ref_taxable
        )
        expected_tax = (sub_taxable * pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        sub_tax = _smart_to_try(ts.find("cbc:TaxAmount", NS), f"{fid}:TaxAmount", currency, ex_rate, expected_tax)
        ex = (ts.findtext("cac:TaxCategory/cbc:TaxExemptionReasonCode", "", NS) or "").strip()
        kdv_lines.append(TaxLine(pct, sub_taxable, sub_tax, ex))
        kdv_total_try += sub_tax

    w_pct, w_amt_try, w_code = Decimal("0.00"), Decimal("0.00"), ""
    for ws in root.findall("cac:WithholdingTaxTotal/cac:TaxSubtotal", NS):
        w_pct = parse_xml_decimal(ws.findtext("cbc:Percent", "0", NS), f"{fid}:WithholdingPercent")
        expected_w = (kdv_total_try * w_pct / Decimal("100")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        w_amt_try += _smart_to_try(
            ws.find("cbc:TaxAmount", NS), f"{fid}:WithholdingAmount", currency, ex_rate, expected_w
        )
        w_code = (ws.findtext("cac:TaxCategory/cac:TaxScheme/cbc:TaxTypeCode", "", NS) or "").strip()
    return kdv_lines, kdv_total_try, w_pct, w_code, w_amt_try


def _extract_signing_time(root: ET.Element) -> str:
    for el in root.iter():
        tag = el.tag.split("}", 1)[-1] if "}" in el.tag else el.tag
        if tag == "SignedSignatureProperties":
            for child in el.iter():
                ctag = child.tag.split("}", 1)[-1] if "}" in child.tag else child.tag
                if ctag == "SigningTime" and child.text and child.text.strip():
                    return child.text.strip()
    for el in root.iter():
        tag = el.tag.split("}", 1)[-1] if "}" in el.tag else el.tag
        if tag == "SigningTime" and el.text and el.text.strip():
            return el.text.strip()
    return ""


def parse_raw_xml(xml_bytes: bytes, source_name: str) -> tuple[dict | None, str | None]:
    if len(xml_bytes) > MAX_XML_BYTES:
        return None, f"XML boyut sınırı aşıldı ({source_name})"
    try:
        root = ET.fromstring(xml_bytes)
    except Exception as exc:
        return None, f"Bozuk XML atlandı ({source_name}): {exc}"

    local_tag = root.tag.split("}")[-1] if "}" in root.tag else root.tag
    if local_tag not in ("Invoice", "CreditNote"):
        return None, None

    fid = (root.findtext("cbc:ID", "", NS) or "").strip()
    currency = (root.findtext("cbc:DocumentCurrencyCode", "TRY", NS) or "TRY").strip().upper()
    ex_rate, rate_err = _extract_exchange_rate(root, fid, currency)
    if rate_err or ex_rate is None:
        return None, rate_err

    svkn, sname = _extract_party_info(root, "cac:AccountingSupplierParty", include_person=True)
    cvkn, cname = _extract_party_info(root, "cac:AccountingCustomerParty", include_person=True)
    raw_matrah = parse_xml_decimal(
        root.findtext("cac:LegalMonetaryTotal/cbc:TaxExclusiveAmount", "0", NS), f"{fid}:TaxExclusiveAmount"
    )
    matrah_try = (raw_matrah * ex_rate).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    kdv_lines, kdv_total_try, w_pct, w_code, w_amt_try = _extract_kdv_and_withholding(
        root, fid, currency, ex_rate, matrah_try
    )
    type_tag = "cbc:InvoiceTypeCode" if local_tag == "Invoice" else "cbc:CreditNoteTypeCode"
    item_names = " | ".join(
        (el.text or "").strip() for el in root.findall("cac:InvoiceLine/cac:Item/cbc:Name", NS) if el.text
    )
    return {
        "root_tag": local_tag,
        "issue_date": (root.findtext("cbc:IssueDate", "", NS) or "").strip(),
        "issue_time": (root.findtext("cbc:IssueTime", "", NS) or "").strip(),
        "signing_time": _extract_signing_time(root),
        "profile_id": (root.findtext("cbc:ProfileID", "", NS) or "").strip(),
        "invoice_id": fid,
        "uuid": (root.findtext("cbc:UUID", "", NS) or "").strip(),
        "invoice_type": (root.findtext(type_tag, "", NS) or local_tag.upper()).strip(),
        "supplier_vkn": svkn,
        "supplier_name": sname,
        "customer_vkn": cvkn,
        "customer_name": cname,
        "currency": currency,
        "exchange_rate": ex_rate,
        "tax_exclusive_try": matrah_try,
        "kdv_lines": kdv_lines,
        "kdv_total_try": kdv_total_try,
        "withholding_rate": w_pct,
        "withholding_code": w_code,
        "withholding_amount_try": w_amt_try,
        "item_names": item_names,
    }, None


def _append_parsed_xml(
    xml_bytes: bytes,
    source_name: str,
    raw_list: list[dict],
    parse_errors: list[str],
    *,
    require_invoice_id: bool,
) -> None:
    parsed, err = parse_raw_xml(xml_bytes, source_name)
    if err:
        parse_errors.append(err)
    elif parsed and (not require_invoice_id or parsed["invoice_id"]):
        raw_list.append(parsed)


def _walk_zip_entries(
    zf: zipfile.ZipFile,
    raw_list: list[dict],
    parse_errors: list[str],
    total_read_bytes: int,
    *,
    require_invoice_id: bool,
    depth: int,
    max_depth: int,
) -> int:
    if depth > max_depth:
        parse_errors.append(f"ZIP iç içe derinlik sınırı ({max_depth}) aşıldı.")
        return total_read_bytes
    for info in zf.infolist():
        if info.is_dir() or "__MACOSX" in info.filename or Path(info.filename).name.startswith("._"):
            continue
        total_read_bytes += info.file_size
        if total_read_bytes > MAX_TOTAL_ZIP_BYTES:
            raise RuntimeError("ZIP arşiv toplam boyutu güvenlik sınırını (250 MB) aştı.")
        low = info.filename.lower()
        if low.endswith(".zip"):
            try:
                with zipfile.ZipFile(io.BytesIO(zf.read(info.filename))) as inner_zf:
                    total_read_bytes = _walk_zip_entries(
                        inner_zf,
                        raw_list,
                        parse_errors,
                        total_read_bytes,
                        require_invoice_id=require_invoice_id,
                        depth=depth + 1,
                        max_depth=max_depth,
                    )
            except RuntimeError:
                raise
            except Exception as exc:
                parse_errors.append(f"İç ZIP okunamadı ({info.filename}): {exc}")
        elif low.endswith(".xml"):
            _append_parsed_xml(
                zf.read(info.filename),
                info.filename,
                raw_list,
                parse_errors,
                require_invoice_id=require_invoice_id,
            )
    return total_read_bytes


def collect_raw_xmls(
    work_dir: Path,
    *,
    include_loose_xml: bool = False,
    require_invoice_id: bool = True,
    max_depth: int = 16,
) -> tuple[list[dict], list[str]]:
    raw_list: list[dict] = []
    parse_errors: list[str] = []
    total_read_bytes = 0

    if include_loose_xml:
        for p in sorted(work_dir.glob("*.[xX][mM][lL]")):
            _append_parsed_xml(p.read_bytes(), p.name, raw_list, parse_errors, require_invoice_id=require_invoice_id)

    for zp in sorted(work_dir.glob("*.[zZ][iI][pP]")):
        try:
            with zipfile.ZipFile(zp) as zf:
                total_read_bytes = _walk_zip_entries(
                    zf,
                    raw_list,
                    parse_errors,
                    total_read_bytes,
                    require_invoice_id=require_invoice_id,
                    depth=0,
                    max_depth=max_depth,
                )
        except RuntimeError:
            raise
        except Exception as exc:
            parse_errors.append(f"ZIP okunamadı ({zp.name}): {exc}")
    return raw_list, parse_errors


def _infer_vkn_and_period(
    raw_list: list[dict], pdf_vkn: str, hint_period: str, parse_errors: list[str]
) -> tuple[str, str, str]:
    vkn_names: dict[str, str] = {}
    vkn_counter: Counter = Counter()
    period_counter: Counter = Counter()

    for r in raw_list:
        for vk_key, nm_key in (("supplier_vkn", "supplier_name"), ("customer_vkn", "customer_name")):
            if r[vk_key]:
                vkn_counter[r[vk_key]] += 1
                if r[nm_key]:
                    vkn_names[r[vk_key]] = r[nm_key]
        if len(r["issue_date"]) >= 7:
            period_counter[r["issue_date"][:7]] += 1

    xml_inferred_vkn = vkn_counter.most_common(1)[0][0] if vkn_counter else ""
    if xml_inferred_vkn and pdf_vkn and xml_inferred_vkn != pdf_vkn:
        parse_errors.append(
            f"Mükellef VKN Uyuşmazlığı: Önceki ay PDF VKN ({pdf_vkn}) != XML mükellef VKN ({xml_inferred_vkn})!"
        )
    own_vkn = xml_inferred_vkn or pdf_vkn
    if own_vkn and not re.match(r"^\d{10,11}$", own_vkn):
        raise ValueError(f"Geçersiz VKN/TCKN tespit edildi: {own_vkn}")
    detected_company = vkn_names.get(own_vkn, "")
    target_period = hint_period or (period_counter.most_common(1)[0][0] if period_counter else "")
    return own_vkn, detected_company, target_period


def parse_all_zips_auto(
    work_dir: Path, pdf_vkn: str, hint_period: str
) -> tuple[list[InvoiceItem], str, str, str, list[str], list[str]]:
    raw_list, parse_errors = collect_raw_xmls(work_dir)
    own_vkn, detected_company, target_period = _infer_vkn_and_period(raw_list, pdf_vkn, hint_period, parse_errors)

    invoices: list[InvoiceItem] = []
    seen_keys: set[tuple[str, str, str]] = set()
    hard_errors: list[str] = list(parse_errors)
    soft_warnings: list[str] = []

    for r in raw_list:
        direction = "GIDEN" if (own_vkn and r["supplier_vkn"] == own_vkn) else "GELEN"
        dedup_key = (direction, r["invoice_id"], r["supplier_vkn"])
        if dedup_key in seen_keys:
            soft_warnings.append(f"Mükerrer XML elendi: {r['invoice_id']} ({direction})")
            continue
        seen_keys.add(dedup_key)

        if target_period and r["issue_date"] and not r["issue_date"].startswith(target_period):
            if direction == "GIDEN":
                hard_errors.append(
                    f"Dönem dışı GİDEN fatura tespit edildi: {r['invoice_id']} ({r['issue_date']}) != {target_period}"
                )
                continue
            soft_warnings.append(
                f"Önceki dönem tarihli GELEN fatura ({r['invoice_id']} / {r['issue_date']}): "
                "KDV-2 kapsamı dışı tutuldu, indirim hakkı kontrol edilmeli."
            )

        invoices.append(InvoiceItem(direction=direction, **r))

    return invoices, own_vkn, detected_company, target_period, hard_errors, soft_warnings
