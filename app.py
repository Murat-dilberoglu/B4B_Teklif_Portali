import base64
import io
import json
import os
import re
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET

import fitz
import openpyxl
import pandas as pd
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from rapidfuzz import fuzz

try:
    from rapidocr_onnxruntime import RapidOCR
except Exception:
    RapidOCR = None

import streamlit as st

st.set_page_config(
    page_title="B4B Kurumsal Teklif & Fiyat Portalı",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

TR_MAP = str.maketrans("çğıöşüÇĞİÖŞÜİı", "cgiosuCGIOSUIi")


def norm_text(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return re.sub(r"\s+", " ", str(val).translate(TR_MAP).upper()).strip()


def parse_price(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    s = str(val).strip()
    if not s or s in ("-", "NaN", "nan"):
        return None
    nt = norm_text(s)
    if "FIYAT" in nt or "ISTEY" in nt or "ISTEGIN" in nt:
        return None
    s = s.replace("$", "").replace("€", "").replace("USD", "").replace("EUR", "").strip()
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        num = float(s)
        return num if num > 0 else None
    except ValueError:
        return None


    def fetch_tcmb_rates():
    usd_rate, eur_rate = None, None
    headers = {"User-Agent": "Mozilla/5.0"}
    tcmb_xml = "https://www." + "tcmb.gov.tr" + "/kurlar/today.xml"
    yedek_api = "https://open." + "er-api.com" + "/v6/latest/TRY"
    try:
        req = urllib.request.Request(tcmb_xml, headers=headers)
        with urllib.request.urlopen(req, timeout=8) as resp:
            root = ET.fromstring(resp.read())
        for cur in root.findall("Currency"):
            code = cur.attrib.get("Kod", "")
            selling = cur.findtext("ForexSelling") or cur.findtext("BanknoteSelling")
            if selling and code == "USD":
                usd_rate = float(selling.replace(",", "."))
            elif selling and code == "EUR":
                eur_rate = float(selling.replace(",", "."))
    except Exception:
        pass

    if usd_rate is None or eur_rate is None:
        try:
            req = urllib.request.Request(yedek_api, headers=headers)
            with urllib.request.urlopen(req, timeout=8) as resp:
                rates = json.loads(resp.read().decode("utf-8")).get("rates", dict())
            if usd_rate is None and rates.get("USD"):
                usd_rate = round(1.0 / float(rates["USD"]), 4)
            if eur_rate is None and rates.get("EUR"):
                eur_rate = round(1.0 / float(rates["EUR"]), 4)
        except Exception:
            pass
    return usd_rate, eur_rate



def detect_group(text, raw_group=""):
    rg = norm_text(raw_group)
    nt = norm_text(text)

    if "ARK ALGILAMA" in rg or "FAFDD" in rg or "ARK ALGIL" in nt or "FAFDD" in nt or "AFDD" in nt:
        return "KACAK_AKIM"
    if "OTOMATIK SIGORTALI KACAK" in rg or "FKM" in nt or "FKN" in nt or "RCBO" in nt:
        return "KACAK_AKIM"
    if "KACAK AKIM" in rg or "RCCB" in nt or "KACAK AKIM" in nt:
        return "KACAK_AKIM"
    if ("30MA" in nt or "300MA" in nt) and "MCCB" not in nt and "SALTER" not in nt and "FGR" not in nt:
        return "KACAK_AKIM"
    if "OTOMATIK SIGORTA" in rg or "MCB" in nt or "OTOMATIK SIGORTA" in nt or "MINYATUR DEVRE" in nt or re.search(r"\bAOS\b", nt):
        return "OTOMATIK_SIGORTA"
    if "ACIK TIP" in rg or "ACB" in nt or "ACIK TIP" in nt:
        return "ACIK_TIP"
    if "SALTER" in rg or "MCCB" in nt or "TERMIK MANYETIK" in nt or re.search(r"\bTMS\b", nt):
        return "TMS"
    if "TERMIK ROLE" in rg or "TERMIK ROLE" in nt or "FTR" in nt:
        return "TERMIK_ROLE"
    if "KONTAKTOR" in rg or "KONTAKTOR" in nt or re.search(r"\bFC-\d", nt) or "FCR" in nt:
        return "KONTAKTOR"
    if "DIKEY YUK" in rg or "FVS" in nt:
        return "FVS"
    if "YATAY YUK" in rg or any(k in nt for k in ("FHS", "FSF", "FLS", "YUK AYIRICI")):
        return "YATAY_YUK"
    if "NH SIGORTA" in rg or re.search(r"\bNHC?00|\bNH[0-4]\b", nt):
        return "NH_SIGORTA"
    if "AKIM TRAFO" in rg or "AKIM TRAFO" in nt or re.search(r"\bCT\b", nt) or "FAT" in nt:
        return "AKIM_TRAFOSU"
    if "PAKO" in rg or "PAKO" in nt or "PAKET SALTER" in nt or "FCS" in nt:
        return "PAKO_SALTER"
    if "OLCU ALETI" in rg or any(k in nt for k in ("AMPERMETRE", "VOLTMETRE", "MULTIMETRE", "DEMANTMETRE", "FREKANSMETRE")):
        return "OLCU_ALETI"
    if "PARAFUD" in rg or "PARAFUD" in nt or "FSPD" in nt:
        return "PARAFUDR"
    if "KONDANSATOR" in rg or "KONDANSATOR" in nt or "FEK" in nt:
        return "KONDANSATOR"
    return "DIGER"


def extract_poles(text):
    nt = norm_text(text)
    if "1P+N" in nt or "1PNFE" in nt or "1PN" in nt or "FAZ+NOTR" in nt:
        return "1P+N"
    if "3P+N" in nt or "3PN" in nt:
        return "3P+N"
    m_x = re.search(r"\b([1234])\s*X\s*\d", nt)
    if m_x:
        return f"{m_x.group(1)}P"
    m_p = re.search(r"\b([1234])\s*P\b", nt)
    if m_p:
        return f"{m_p.group(1)}P"
    m_k = re.search(r"\b([1234])\s*KUTUP", nt)
    if m_k:
        return f"{m_k.group(1)}P"
    return ""


def extract_ka(text):
    nt = norm_text(text).replace(",", ".")
    m = re.search(r"\b(4\.5|6|10|18|25|35|36|50|55|65|70|80|100|120)\s*KA\b", nt)
    return f"{m.group(1)}kA" if m else ""


def extract_ma(text):
    nt = norm_text(text)
    if "300MA" in nt:
        return "300mA"
    if "30MA" in nt:
        return "30mA"
    return ""


def extract_curve(text):
    nt = norm_text(text)
    m = re.search(r"\b([BCD])\s*(?:TIPI|TIP)\b", nt)
    if m:
        return m.group(1)
    m2 = re.search(r"\b([BCD])(0\.5|1|2|4|6|10|13|15|16|20|25|32|40|50|63)\b", nt)
    if m2:
        return m2.group(1)
    return ""


def extract_amper_or_range(text, group):
    nt = norm_text(text).replace(",", ".")
    if group == "TERMIK_ROLE":
        m_rng = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|\.\.)\s*(\d+(?:\.\d+)?)", nt)
        if m_rng:
            return (float(m_rng.group(1)), float(m_rng.group(2)))
    m_ct = re.search(r"\b(\d+)\s*/\s*5\s*A?\b", nt)
    if m_ct:
        return f"{m_ct.group(1)}/5A"
    m_after_x = re.search(r"\b[1234]\s*X\s*(\d+(?:\.\d+)?)\s*A?\b", nt)
    if m_after_x:
        return float(m_after_x.group(1))
    m_curve_amp = re.search(r"\b[BCD](\d+(?:\.\d+)?)\s*A?\b", nt)
    if m_curve_amp:
        return float(m_curve_amp.group(1))
    m_ac3 = re.search(r"AC3\s*:\s*(\d+(?:\.\d+)?)\s*A?", nt)
    if m_ac3:
        return float(m_ac3.group(1))
    m_a = re.search(r"\b(\d+(?:\.\d+)?)\s*A\b", nt)
    if m_a:
        return float(m_a.group(1))
    return None


def classify_variant(group, desc, code):
    nt = norm_text(desc)
    nc = norm_text(code)

    if group == "OTOMATIK_SIGORTA":
        return "Home Serisi" if "HOME" in nt else "Normal Seri"

    if group == "KACAK_AKIM":
        if "FAFDD" in nt or "ARK ALGIL" in nt:
            sub = "A Tipi" if "A TIPI" in nt else "AC Tipi"
            return f"FAFDD ({sub})"
        if "FKN" in nt or "1PNFE" in nt:
            return "FKN (1PNFE)"
        if "FKM" in nt:
            return "FKM (1PN)"
        if "FK2R" in nt or "FK4R" in nt or "KENDINDEN KURMALI" in nt:
            return "Kendinden Kurmalı (FK2R/FK4R)"
        if "-A+S" in nt:
            return "A+S Tipi"
        if "-S " in nt or "SELEKTIF" in nt:
            return "AC+S Tipi"
        if "-B " in nt or nc.endswith(("B025", "B040", "B063")):
            return "B Tipi"
        if "-A " in nt:
            return "A Tipi"
        return "AC Tipi"

    if group == "TMS":
        if "ASIRI YUK KORUMASIZ" in nt:
            return "Aşırı Yük Korumasız"
        if "(0.4-1)IN" in nt or "(0,4-1)IN" in nt:
            return "Elektronik"
        has_th = any(k in nt for k in ("(0.7-1)IN", "(0,7-1)IN", "(0.8-1)IN", "(0,8-1)IN"))
        has_mg = any(k in nt for k in ("(5-10)IN", "(4-8)IN", "(5-8)IN", "(4-6)IN"))
        if has_th and has_mg:
            return "Termik Ayarlı - Manyetik Ayarlı"
        if has_th:
            return "Termik Ayarlı - Manyetik Sabit"
        return "Sabit"

    if group == "KONTAKTOR":
        coil = "230Vac"
        m_coil = re.search(r"US\s*:\s*([0-9A-Z./\- ]+?)(?:\s+1N|\s+2N|\s+4N|$)", nt)
        if m_coil:
            coil = m_coil.group(1).strip()
        pole = extract_poles(nt) or "3P"
        return f"{pole} / {coil}"

    if group == "FVS":
        parts = list()
        parts.append("Birlikte Açmalı" if "BIRLIKTE ACMALI" in nt else "Ayrı Açmalı")
        if "YANDAN CIKISLI" in nt:
            parts.append("Yandan Çıkışlı")
        return " - ".join(parts)

    if group == "YATAY_YUK":
        if "FHS" in nt:
            seri = "FHS"
        elif "FSF" in nt:
            seri = "FSF"
        elif "ENVERSOR" in nt or "EV " in nt:
            seri = "Enversör (FLS-EV)"
        else:
            seri = "FLS"
        kapak = "Terminal Kapaklı" if "TERMINAL KAPAKLI" in nt else "Kapaksız"
        return f"{seri} ({kapak})"

    if group == "NH_SIGORTA":
        boy = "NH00"
        for b in ("NHC00", "NH00", "NH1C", "NH1", "NH2C", "NH2", "NH3", "NH4", "NH0"):
            if b in nt:
                boy = "NH00" if b == "NHC00" else b
                break
        ind = "Çift İndikatör" if ("-DI" in nt or "CIFT" in nt) else "Tek İndikatör"
        volt = "800Vac" if "800V" in nt else "500Vac"
        return f"{boy} / {ind} / {volt}"

    if group == "AKIM_TRAFOSU":
        govde = "Baralı" if "FAT30B" in nt else "Barasız"
        if "DAR TIP" in nt:
            tip = "Dar Tip"
        elif "CLAMP" in nt:
            tip = "Clamp Tip"
        elif "SPLIT" in nt:
            tip = "Split Tip"
        else:
            tip = "Standart"
        va_m = re.search(r"(\d+(?:[.,]\d+)?)\s*VA", nt)
        va = f"{va_m.group(1)}VA" if va_m else ""
        cl = "Cl.1" if ("CL.1" in nt or "CL:1" in nt) else "Cl.0,5"
        muhur = "Mühürlü" if "MUHURLU" in nt else "Mühürsüz"
        return f"{govde} / {tip} / {va} / {cl} / {muhur}"

    if group == "PAKO_SALTER":
        for fn in ("(0-1)", "(1-0-2)", "YILDIZ-UCGEN", "ENVERSOR", "VOLT. KOM.", "AMP. KOM.", "EMNIYET"):
            if fn in nt:
                return fn.strip("()")
        return "0-1"

    if group == "OLCU_ALETI":
        ebat = "72x72" if "72" in nt else "96x96"
        bag = "Direkt" if "DRK" in nt else "X/5"
        return f"{ebat} / {bag}"

    return "Standart"


@st.cache_data(show_spinner=False)
def parse_catalog_bytes(file_name, file_bytes):
    bio = io.BytesIO(file_bytes)
    ext = file_name.split(".")[-1].lower()
    items = list()

    if ext in ("xlsx", "xls", "csv"):
        xls = pd.ExcelFile(bio) if ext != "csv" else None
        sheets = list(xls.sheet_names) if xls else list((None,))

        chosen_df = None
        for sh in sheets:
            bio.seek(0)
            raw = pd.read_excel(bio, sheet_name=sh, header=None) if sh is not None else pd.read_csv(bio, header=None)
            for idx, row in raw.iterrows():
                joined = norm_text(" ".join(str(x) for x in row.values if pd.notna(x)))
                if "KATALOG KODU" in joined and ("MAMUL ANA GRUBU" in joined or "URUN TIPI" in joined):
                    cand = raw.iloc[idx + 1 :].copy()
                    cand.columns = list(str(x).replace("\n", " ").strip() for x in raw.iloc[idx].values)
                    chosen_df = cand
                    break
            if chosen_df is not None:
                break

        if chosen_df is not None:
            usd_col = next((c for c in chosen_df.columns if "USD" in norm_text(c)), None)
            eur_col = next((c for c in chosen_df.columns if "EUR" in norm_text(c)), None)
            for _, r in chosen_df.iterrows():
                code = str(r.get("Katalog Kodu", "")).strip()
                desc = str(r.get("Ürün Tanımı", "")).strip()
                if not code or code in ("nan", "None") or not desc or desc in ("nan", "None"):
                    continue
                raw_group = str(r.get("Mamul Ana Grubu", "")).strip()
                usd_val = parse_price(r.get(usd_col)) if usd_col else None
                eur_val = parse_price(r.get(eur_col)) if eur_col else None

                if eur_val is not None and eur_val > 0:
                    currency, price, missing = "EUR", eur_val, False
                elif usd_val is not None and usd_val > 0:
                    currency, price, missing = "USD", usd_val, False
                else:
                    currency = "EUR" if "FVS" in norm_text(desc) else "USD"
                    price, missing = 0.0, True

                grp = detect_group(desc, raw_group)
                items.append({
                    "kod": code,
                    "ad": desc,
                    "ana_grup": grp,
                    "ham_grup": raw_group or grp,
                    "varyant": classify_variant(grp, desc, code),
                    "kutup": extract_poles(desc),
                    "ka": extract_ka(desc),
                    "ma": extract_ma(desc),
                    "egri": extract_curve(desc),
                    "amper": extract_amper_or_range(desc, grp),
                    "para_birimi": currency,
                    "fiyat": price,
                    "fiyat_eksik": missing,
                    "arama": norm_text(f"{code} {desc} {raw_group}"),
                })
            return items

        seen = dict()
        for sh in sheets:
            bio.seek(0)
            raw = pd.read_excel(bio, sheet_name=sh, header=None) if sh is not None else pd.read_csv(bio, header=None)
            for _, row in raw.iterrows():
                vals = list(str(x).strip() for x in row.values if pd.notna(x) and str(x).strip())
                if len(vals) < 2:
                    continue
                c_idx = next((i for i, v in enumerate(vals) if re.match(r"^(?:[A-Z0-9]{2}-|YP-)", v)), None)
                if c_idx is None or c_idx + 1 >= len(vals):
                    continue
                code = vals.pop(c_idx)
                desc = vals.pop(c_idx) if c_idx < len(vals) else code
                price = parse_price(next(iter(reversed(vals)), None))
                grp = detect_group(desc)
                if code not in seen:
                    seen[code] = {
                        "kod": code,
                        "ad": desc,
                        "ana_grup": grp,
                        "ham_grup": grp,
                        "varyant": classify_variant(grp, desc, code),
                        "kutup": extract_poles(desc),
                        "ka": extract_ka(desc),
                        "ma": extract_ma(desc),
                        "egri": extract_curve(desc),
                        "amper": extract_amper_or_range(desc, grp),
                        "para_birimi": "EUR" if grp == "FVS" else "USD",
                        "fiyat": price if price is not None else 0.0,
                        "fiyat_eksik": price is None,
                        "arama": norm_text(f"{code} {desc}"),
                    }
        return list(seen.values())

    doc = fitz.open(stream=file_bytes, filetype="pdf")
    code_re = re.compile(r"\b(?:[A-Z0-9#Δ]{2}-[A-Z0-9#Δ]{4,6}-[A-Z0-9#Δ]{3,6}|YP-[A-Z0-9-]+)\b")
    for page in doc:
        for line in page.get_text("text").split("\n"):
            m = code_re.search(line)
            if not m:
                continue
            code = m.group(0)
            nums = re.findall(r"(\d{1,3}(?:\.\d{3})*,\d{2})", line)
            price = parse_price(next(iter(reversed(nums)), None))
            desc = line.replace(code, "").strip()
            grp = detect_group(desc)
            items.append({
                "kod": code,
                "ad": desc or code,
                "ana_grup": grp,
                "ham_grup": grp,
                "varyant": classify_variant(grp, desc, code),
                "kutup": extract_poles(desc),
                "ka": extract_ka(desc),
                "ma": extract_ma(desc),
                "egri": extract_curve(desc),
                "amper": extract_amper_or_range(desc, grp),
                "para_birimi": "EUR" if grp == "FVS" else "USD",
                "fiyat": price if price is not None else 0.0,
                "fiyat_eksik": price is None,
                "arama": norm_text(f"{code} {desc}"),
            })
    return items
def read_customer_requests(files, prompt_text):
    requests = list()
    if prompt_text and prompt_text.strip():
        for line in prompt_text.strip().split("\n"):
            line = line.strip()
            if len(line) < 2:
                continue
            qty = 1
            m_q = re.search(r"(\d+)\s*(?:adet|ad|pcs)\b", line, re.IGNORECASE)
            if m_q:
                qty = int(m_q.group(1))
            requests.append((line, qty))

    for f in files or tuple():
        f.seek(0)
        ext = f.name.split(".")[-1].lower()
        if ext in ("xlsx", "xls", "csv"):
            df = pd.read_excel(f, header=None) if ext != "csv" else pd.read_csv(f, header=None)
            for _, row in df.iterrows():
                cells = list(str(x).strip() for x in row.values if pd.notna(x) and str(x).strip())
                if not cells:
                    continue
                if any(norm_text(c) in ("URUN", "MALZEME", "ADET", "MIKTAR", "ACIKLAMA") for c in cells):
                    continue
                txt = next(iter(cells))
                qty = 1
                if len(cells) >= 2:
                    try:
                        qty = max(1, int(float(next(iter(reversed(cells))).replace(",", "."))))
                    except ValueError:
                        pass
                requests.append((txt, qty))
        elif ext == "pdf":
            doc = fitz.open(stream=f.read(), filetype="pdf")
            for page in doc:
                for line in page.get_text("text").split("\n"):
                    if len(line.strip()) > 3:
                        requests.append((line.strip(), 1))
        elif ext in ("png", "jpg", "jpeg") and RapidOCR is not None:
            ocr = RapidOCR()
            res, _ = ocr(f.read())
            if res:
                for line in res:
                    if isinstance(line, (list, tuple)) and len(line) >= 2:
                        t_line = str(line[1]).strip()
                        if len(t_line) > 3:
                            requests.append((t_line, 1))
    return requests


def match_requests(catalog, requests, default_discount, use_home_series=False):
    matched = list()
    unmatched = list()
    contactor_pole_seen = "3P"

    for req_text, qty in requests:
        nt = norm_text(req_text)
        grp = detect_group(req_text)
        pole = extract_poles(req_text)
        ka = extract_ka(req_text)
        ma = extract_ma(req_text)
        curve = extract_curve(req_text)
        amp = extract_amper_or_range(req_text, grp)

        if grp == "KONTAKTOR":
            pole = pole or "3P"
            contactor_pole_seen = pole

        pool = list(c for c in catalog if c["ana_grup"] == grp) if grp != "DIGER" else list(catalog)
        if not pool:
            unmatched.append({
                "Talep Edilen": req_text,
                "Ürün Kodu": "",
                "Ürün Açıklaması": req_text,
                "Adet": qty,
                "Para Birimi": "USD",
                "Liste Fiyatı": 0.0,
                "İskonto (%)": float(default_discount),
                "Sebep": "Katalogda uygun ürün grubu bulunamadı.",
            })
            continue

        if grp == "OTOMATIK_SIGORTA":
            if pole:
                pool = list(c for c in pool if c["kutup"] == pole) or pool
            if ka:
                pool = list(c for c in pool if c["ka"] == ka) or pool
            if curve:
                pool = list(c for c in pool if c["egri"] == curve) or pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool
            target_var = "Home Serisi" if use_home_series else "Normal Seri"
            v_pool = list(c for c in pool if c["varyant"] == target_var)
            if v_pool:
                pool = v_pool

        elif grp == "KACAK_AKIM":
            wants_ark = "ARK ALGIL" in nt or "FAFDD" in nt or "AFDD" in nt
            if wants_ark:
                ark_pool = list(c for c in pool if "FAFDD" in c["varyant"])
                if ark_pool:
                    pool = ark_pool
                if curve:
                    pool = list(c for c in pool if c["egri"] == curve) or pool
            elif pole == "1P+N":
                fkn_pool = list(c for c in pool if c["varyant"] == "FKN (1PNFE)")
                if fkn_pool:
                    pool = fkn_pool
            else:
                a_pool = list(c for c in pool if c["varyant"] == "A Tipi")
                if a_pool:
                    pool = a_pool
            if pole and not wants_ark:
                pool = list(c for c in pool if c["kutup"] == pole) or pool
            if ka:
                pool = list(c for c in pool if c["ka"] == ka) or pool
            if ma:
                pool = list(c for c in pool if c["ma"] == ma) or pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "TMS":
            sabit_pool = list(c for c in pool if c["varyant"] == "Sabit")
            if sabit_pool:
                pool = sabit_pool
            if pole:
                pool = list(c for c in pool if c["kutup"] == pole) or pool
            if ka:
                pool = list(c for c in pool if c["ka"] == ka) or pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "KONTAKTOR":
            pool = list(c for c in pool if c["kutup"] == pole) or pool
            coil_pool = list(c for c in pool if "230VAC" in norm_text(c["ad"]))
            if coil_pool:
                pool = coil_pool
            if isinstance(amp, float):
                ac3_pool = list(c for c in pool if c["amper"] == amp)
                if ac3_pool:
                    pool = ac3_pool

        elif grp == "TERMIK_ROLE":
            pole_pref = pole or contactor_pole_seen
            if pole_pref == "4P":
                p_pool = list(c for c in pool if "4P" in norm_text(c["ad"]))
            else:
                p_pool = list(c for c in pool if "4P" not in norm_text(c["ad"]))
            if p_pool:
                pool = p_pool
            if isinstance(amp, tuple):
                lo, hi = amp
                rng_items = list(c for c in pool if isinstance(c["amper"], tuple))
                if rng_items:
                    rng_items.sort(key=lambda c: abs(c["amper"][0] - lo) + abs(c["amper"][1] - hi))
                    pool = list((next(iter(rng_items)),))

        elif grp == "FVS":
            ayri_pool = list(c for c in pool if c["varyant"].startswith("Ayrı Açmalı"))
            if ayri_pool:
                pool = ayri_pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "YATAY_YUK":
            if "FSF" in nt:
                fsf_kap = list(c for c in pool if "FSF (Terminal Kapaklı)" in c["varyant"])
                pool = fsf_kap or pool
            else:
                fhs_pool = list(c for c in pool if c["varyant"].startswith("FHS"))
                if fhs_pool:
                    pool = fhs_pool
            if pole:
                pool = list(c for c in pool if c["kutup"] == pole) or pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "NH_SIGORTA":
            if "ALTLIK" not in nt:
                pool = list(c for c in pool if "ALTLI" not in norm_text(c["ad"])) or pool
                ind_pool = list(c for c in pool if "Çift İndikatör" in c["varyant"] and "500Vac" in c["varyant"])
                if ind_pool:
                    pool = ind_pool
                if isinstance(amp, float) and amp <= 160:
                    nh00_pool = list(c for c in pool if c["varyant"].startswith("NH00"))
                    if nh00_pool:
                        pool = nh00_pool
                else:
                    no_nh0 = list(c for c in pool if not c["varyant"].startswith("NH0 "))
                    if no_nh0:
                        pool = no_nh0
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "AKIM_TRAFOSU":
            barasiz = list(c for c in pool if c["varyant"].startswith("Barasız"))
            if barasiz:
                pool = barasiz
            if isinstance(amp, str):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "PAKO_SALTER":
            istenen_fn = None
            for fn in ("1-0-2", "0-1", "YILDIZ", "ENVERSOR", "EMNIYET"):
                if fn in nt or ("1-0-" in nt and fn == "1-0-2"):
                    istenen_fn = fn
                    break
            hedef = istenen_fn or "0-1"
            fn_pool = list(c for c in pool if hedef in norm_text(c["varyant"]))
            if fn_pool:
                pool = fn_pool
            if pole:
                pool = list(c for c in pool if c["kutup"] == pole) or pool
            if isinstance(amp, float):
                pool = list(c for c in pool if c["amper"] == amp) or pool

        elif grp == "OLCU_ALETI":
            olcu_pool = list(c for c in pool if c["varyant"].startswith("96x96"))
            if olcu_pool:
                pool = olcu_pool

        priced = list(c for c in pool if not c["fiyat_eksik"] and c["fiyat"] > 0)
        if priced:
            priced.sort(key=lambda c: (c["fiyat"], -fuzz.token_set_ratio(nt, c["arama"])))
            best = next(iter(priced))
            matched.append({
                "Talep Edilen": req_text,
                "Ürün Kodu": best["kod"],
                "Ürün Açıklaması": best["ad"],
                "Ana Grup": best["ana_grup"],
                "Tip / Varyant": best["varyant"],
                "Adet": qty,
                "Para Birimi": best["para_birimi"],
                "Liste Fiyatı": float(best["fiyat"]),
                "İskonto (%)": float(default_discount),
            })
        else:
            best = next(iter(pool))
            unmatched.append({
                "Talep Edilen": req_text,
                "Ürün Kodu": best["kod"],
                "Ürün Açıklaması": best["ad"],
                "Adet": qty,
                "Para Birimi": best["para_birimi"],
                "Liste Fiyatı": 0.0,
                "İskonto (%)": float(default_discount),
                "Sebep": "Katalogda 'Fiyat İsteğiniz' olarak geçiyor; liste fiyatını elle girin.",
            })

    return matched, unmatched


def build_excel(df_all, seller_info, buyer_info, offer_no, validity_note, payment_note, kdv_rate, logo_bytes, accent_hex):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "B4B Fiyat Teklifi"
    hex_clean = accent_hex.lstrip("#")

    title_font = Font(name="Calibri", size=12, bold=True, color=hex_clean)
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    hdr_fill = PatternFill(start_color=hex_clean, end_color=hex_clean, fill_type="solid")
    border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    if logo_bytes:
        img = XLImage(io.BytesIO(logo_bytes))
        img.width = 120
        img.height = 56
        ws.add_image(img, "G1")

    ws["A1"] = "TEKLİFİ VEREN FİRMA"
    ws["A1"].font = title_font
    ws["A2"] = seller_info
    ws["A2"].alignment = Alignment(wrap_text=True)

    ws["D1"] = "TEKLİF VERİLEN FİRMA / BAYİ"
    ws["D1"].font = title_font
    ws["D2"] = buyer_info
    ws["D2"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[2].height = 48

    ws["A4"] = f"Teklif No: {offer_no}  |  Tarih: {pd.Timestamp.now().strftime('%d.%m.%Y')}  |  Opsiyon: {validity_note}"
    ws["A4"].font = Font(bold=True)

    headers = ("Katalog Kodu", "Ürün Açıklaması", "Adet", "Döviz", "Liste Fiyatı", "İskonto (%)", "Net Birim", "Tutar (KDV Hariç)")
    for c_i, h in enumerate(headers, 1):
        cell = ws.cell(row=6, column=c_i, value=h)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center")
        cell.border = border

    totals = {"USD": 0.0, "EUR": 0.0}
    r_i = 7
    for _, row in df_all.iterrows():
        qty = int(row["Adet"])
        cur = str(row["Para Birimi"]).upper()
        totals[cur] = totals.get(cur, 0.0)
        lst = float(row["Liste Fiyatı"])
        isk = float(row["İskonto (%)"])
        net_u = lst * (1.0 - isk / 100.0)
        line_t = net_u * qty
        totals[cur] += line_t

        vals = (row["Ürün Kodu"], row["Ürün Açıklaması"], qty, cur, round(lst, 2), round(isk, 2), round(net_u, 2), round(line_t, 2))
        for c_i, v in enumerate(vals, 1):
            cell = ws.cell(row=r_i, column=c_i, value=v)
            cell.border = border
            if c_i in (5, 7, 8):
                cell.number_format = "#,##0.00"
        r_i += 1

    r_i += 1
    for cur in ("USD", "EUR"):
        sub = totals.get(cur, 0.0)
        if sub > 0:
            kdv_val = sub * (kdv_rate / 100.0)
            grand = sub + kdv_val
            for lbl, amount in (
                (f"{cur} Ara Toplam (KDV Hariç):", sub),
                (f"{cur} KDV (%{kdv_rate}):", kdv_val),
                (f"{cur} GENEL TOPLAM:", grand),
            ):
                ws.cell(row=r_i, column=7, value=lbl).font = Font(bold=True)
                cc = ws.cell(row=r_i, column=8, value=round(amount, 2))
                cc.font = Font(bold=True)
                cc.number_format = "#,##0.00"
                r_i += 1

    r_i += 1
    ws.cell(row=r_i, column=1, value="ÖDEME YÖNTEMİ VE KOŞULLAR:").font = Font(bold=True, color=hex_clean)
    ws.cell(row=r_i + 1, column=1, value=payment_note or "Belirtilmedi.")
    ws.cell(row=r_i, column=7, value="KAŞE & İMZA").font = Font(bold=True, color=hex_clean)

    for i, w in enumerate((19, 46, 9, 9, 15, 13, 15, 18), 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


def build_pdf(df_all, seller_info, buyer_info, offer_no, validity_note, payment_note, kdv_rate, logo_bytes, accent_hex):
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    candidates = (
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
    )
    font_path = next((p for p in candidates if os.path.exists(p)), "")
    font_name = "b4b_font" if font_path else "helv"
    if font_path:
        page.insert_font(fontname="b4b_font", fontfile=font_path)


    hx = accent_hex.lstrip("#")
    accent = (int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0)

    page.draw_rect(fitz.Rect(28, 24, 567, 90), color=accent, fill=accent)
    page.insert_text((42, 50), "B4B KURUMSAL FİYAT TEKLİFİ", fontsize=15, color=(1, 1, 1), fontname=font_name)
    page.insert_text(
        (42, 71),
        f"Teklif No: {offer_no}  |  Tarih: {pd.Timestamp.now().strftime('%d.%m.%Y')}  |  Opsiyon: {validity_note}",
        fontsize=8.3,
        color=(0.92, 0.95, 1),
        fontname=font_name,
    )
    if logo_bytes:
        page.insert_image(fitz.Rect(465, 30, 555, 84), stream=logo_bytes)

    page.insert_text((32, 110), "Teklifi Veren Firma:", fontsize=8.5, color=accent, fontname=font_name)
    y_s = 123
    for line in seller_info.split("\n")[:3]:
        page.insert_text((32, y_s), line[:48], fontsize=8, color=(0.1, 0.1, 0.1), fontname=font_name)
        y_s += 11

    page.insert_text((310, 110), "Teklif Verilen Firma / Bayi:", fontsize=8.5, color=accent, fontname=font_name)
    y_b = 123
    for line in buyer_info.split("\n")[:3]:
        page.insert_text((310, y_b), line[:48], fontsize=8, color=(0.1, 0.1, 0.1), fontname=font_name)
        y_b += 11

    y = 162
    page.draw_rect(fitz.Rect(28, y, 567, y + 24), color=accent, fill=accent)
    cols = ((32, "Katalog Kodu"), (116, "Ürün Açıklaması"), (305, "Adet"), (338, "Döviz"), (374, "Liste"), (428, "İsk.%"), (466, "Net"), (516, "Tutar"))
    for xp, title in cols:
        page.insert_text((xp, y + 16), title, fontsize=7.5, color=(1, 1, 1), fontname=font_name)

    y += 40
    totals = {"USD": 0.0, "EUR": 0.0}
    for _, row in df_all.iterrows():
        if y > 700:
            page = doc.new_page(width=595, height=842)
            if os.path.exists(font_path):
                page.insert_font(fontname="b4b_font", fontfile=font_path)
            y = 48
        qty = int(row["Adet"])
        cur = str(row["Para Birimi"]).upper()
        lst = float(row["Liste Fiyatı"])
        isk = float(row["İskonto (%)"])
        net_u = lst * (1.0 - isk / 100.0)
        line_t = net_u * qty
        totals[cur] = totals.get(cur, 0.0) + line_t

        page.insert_text((32, y), str(row["Ürün Kodu"])[:16], fontsize=7.2, fontname=font_name)
        page.insert_text((116, y), str(row["Ürün Açıklaması"])[:38], fontsize=7.2, fontname=font_name)
        page.insert_text((308, y), str(qty), fontsize=7.5, fontname=font_name)
        page.insert_text((340, y), cur, fontsize=7.5, fontname=font_name)
        page.insert_text((374, y), f"{lst:,.2f}", fontsize=7.5, fontname=font_name)
        page.insert_text((430, y), f"%{isk:.0f}", fontsize=7.5, fontname=font_name)
        page.insert_text((466, y), f"{net_u:,.2f}", fontsize=7.5, fontname=font_name)
        page.insert_text((516, y), f"{line_t:,.2f}", fontsize=7.5, fontname=font_name)
        page.draw_line((28, y + 6), (567, y + 6), color=(0.86, 0.88, 0.91), width=0.5)
        y += 19

    y += 14
    page.insert_text((32, y + 14), "ÖDEME YÖNTEMİ VE KOŞULLAR:", fontsize=8.5, color=accent, fontname=font_name)
    page.insert_text((32, y + 29), (payment_note or "Belirtilmedi.")[:62], fontsize=8, fontname=font_name)
    page.draw_rect(fitz.Rect(32, y + 44, 210, y + 96), color=(0.75, 0.78, 0.84), width=0.7)
    page.insert_text((42, y + 58), "KAŞE & İMZA", fontsize=7.5, color=(0.4, 0.45, 0.52), fontname=font_name)

    yt = y
    for cur in ("USD", "EUR"):
        sub = totals.get(cur, 0.0)
        if sub > 0:
            kdv_v = sub * (kdv_rate / 100.0)
            grand = sub + kdv_v
            page.draw_rect(fitz.Rect(345, yt, 567, yt + 54), color=accent, width=0.9)
            page.insert_text((354, yt + 15), f"{cur} Ara Toplam: {sub:,.2f} {cur}", fontsize=8, fontname=font_name)
            page.insert_text((354, yt + 30), f"{cur} KDV (%{kdv_rate}): {kdv_v:,.2f} {cur}", fontsize=8, fontname=font_name)
            page.insert_text((354, yt + 46), f"{cur} GENEL TOPLAM: {grand:,.2f} {cur}", fontsize=8.5, color=accent, fontname=font_name)
            yt += 62

    data = doc.tobytes()
    doc.close()
    return data
with st.sidebar:
    st.markdown("## ⚡ B4B Yönetim Paneli")
    primary_color = st.color_picker("Ana Tema Rengi", "#0B132B")
    accent_color = st.color_picker("Vurgu & Buton Rengi", "#2563EB")

    st.divider()
    st.markdown("### 💾 Firma Profili (Kaydet / Yükle)")
    prof_file = st.file_uploader("Kayıtlı Profil Yükle (.json)", type=("json",), key="prof_loader")
    if prof_file is not None and st.session_state.get("prof_loaded_name") != prof_file.name:
        try:
            pdata = json.loads(prof_file.read().decode("utf-8"))
            st.session_state["seller_text"] = pdata.get("seller_info", "")
            if pdata.get("usd_try"):
                st.session_state["usd_try"] = float(pdata["usd_try"])
            if pdata.get("eur_try"):
                st.session_state["eur_try"] = float(pdata["eur_try"])
            if pdata.get("logo_b64"):
                st.session_state["logo_bytes"] = base64.b64decode(pdata["logo_b64"])
            st.session_state["prof_loaded_name"] = prof_file.name
            st.success("Firma profili yüklendi.")
        except Exception:
            st.warning("Profil dosyası okunamadı.")

    st.markdown("### 🖼️ Firma Logosu")
    logo_upload = st.file_uploader("Logo Yükle (PNG / JPG)", type=("png", "jpg", "jpeg"))
    if logo_upload:
        st.session_state["logo_bytes"] = logo_upload.getvalue()

    st.markdown("### 🏢 Teklifi Veren Firma")
    seller_info = st.text_area(
        "Satıcı Firma Bilgileri",
        value=st.session_state.get(
            "seller_text",
            "ABC Elektrik & Otomasyon A.Ş.\n1. OSB 1. Cad. Sakarya\nTel: 0264 000 00 00 | teklif@abcelektrik.com",
        ),
        height=90,
    )
    st.session_state["seller_text"] = seller_info

    export_payload = {
        "seller_info": seller_info,
        "usd_try": st.session_state.get("usd_try", 43.2036),
        "eur_try": st.session_state.get("eur_try", 50.7105),
        "logo_b64": base64.b64encode(st.session_state["logo_bytes"]).decode("ascii")
        if st.session_state.get("logo_bytes")
        else "",
    }
    st.download_button(
        "💾 Profili Kaydet (.json)",
        data=json.dumps(export_payload, ensure_ascii=False, indent=2).encode("utf-8"),
        file_name="b4b_firma_profili.json",
        mime="application/json",
        use_container_width=True,
    )

    st.markdown("### 🤝 Teklif Verilen Firma / Bayi")
    buyer_info = st.text_area(
        "Müşteri / Bayi Bilgileri",
        value="Örnek Müşteri Elektrik Ltd. Şti.\nSatınalma Departmanı",
        height=80,
    )
    buyer_phone = st.text_input("WhatsApp Telefon (905xxxxxxxxx)", value="905")

    st.divider()
    st.markdown("### 🤖 Yapay Zeka Asistanı")
    gemini_key = st.text_input("Gemini API Anahtarı (İsteğe bağlı)", value="")

st.markdown(
    f"""
    <style>
        .stApp {{ background: #F1F5F9; }}
        .b4b-topbar {{
            background: linear-gradient(125deg, {primary_color} 0%, {accent_color} 100%);
            border-radius: 18px;
            padding: 24px 28px;
            color: #FFFFFF;
            box-shadow: 0 12px 30px rgba(11, 19, 43, 0.16);
            margin-bottom: 18px;
        }}
        .b4b-topbar h1 {{ color: #FFFFFF !important; font-size: 27px !important; margin: 0 !important; font-weight: 800 !important; }}
        .b4b-pill {{
            display: inline-block; margin-top: 8px; padding: 5px 12px;
            border-radius: 999px; background: rgba(255,255,255,0.18); font-size: 12px; font-weight: 600;
        }}
        .b4b-card {{
            background: #FFFFFF; border: 1px solid #E2E8F0; border-top: 4px solid {accent_color};
            border-radius: 14px; padding: 16px 18px; margin-bottom: 10px;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
        }}
        .b4b-card-title {{ color: {primary_color}; font-size: 16px; font-weight: 700; margin-bottom: 4px; }}
        .b4b-card-desc {{ color: #64748B; font-size: 12.5px; }}
        .b4b-kpi {{
            background: #FFFFFF; border-radius: 14px; padding: 14px 18px;
            border-left: 5px solid {accent_color}; box-shadow: 0 4px 12px rgba(15, 23, 42, 0.04);
            margin-bottom: 14px;
        }}
        .b4b-kpi-lbl {{ color: #64748B; font-size: 11px; font-weight: 700; text-transform: uppercase; }}
        .b4b-kpi-val {{ color: #0F172A; font-size: 21px; font-weight: 800; margin-top: 2px; }}
        div.stButton > button {{
            background: linear-gradient(135deg, {accent_color}, {primary_color}) !important;
            color: #FFFFFF !important; border: none !important; border-radius: 10px !important;
            font-weight: 600 !important; padding: 10px 16px !important;
        }}
        div.stDownloadButton > button {{
            background: linear-gradient(135deg, #059669, #047857) !important;
            color: #FFFFFF !important; border: none !important; border-radius: 10px !important;
            font-weight: 600 !important; padding: 10px 16px !important;
        }}
    </style>
    """,
    unsafe_allow_html=True,
)

hdr_l, hdr_r = st.columns((5, 1))
with hdr_l:
    st.markdown(
        """
        <div class="b4b-topbar">
            <h1>⚡ B4B Kurumsal Fiyat &amp; Teklif Portalı</h1>
            <div class="b4b-pill">● USD &amp; EUR Ayrı Toplamlı &nbsp;•&nbsp; Akıllı Katalog Eşleştirme &nbsp;•&nbsp; Çevrimdışı &amp; Yapay Zeka Destekli</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with hdr_r:
    if st.session_state.get("logo_bytes"):
        st.image(st.session_state["logo_bytes"], width=130)
    else:
        st.markdown(
            '<div class="b4b-card" style="text-align:center;"><b>LOGO</b><br><span style="font-size:11px;color:#64748B;">Sol menüden yükleyin</span></div>',
            unsafe_allow_html=True,
        )

if not st.session_state.get("rates_booted"):
    u_auto, e_auto = fetch_tcmb_rates()
    if u_auto:
        st.session_state["usd_try"] = u_auto
    if e_auto:
        st.session_state["eur_try"] = e_auto
    st.session_state["rates_booted"] = True

rate_c1, rate_c2, rate_c3, rate_c4 = st.columns((1.1, 1.2, 1.2, 1.1))
with rate_c1:
    if st.button("📡 TCMB Kurlarını Çek", use_container_width=True):
        u_r, e_r = fetch_tcmb_rates()
        if u_r:
            st.session_state["usd_try"] = u_r
        if e_r:
            st.session_state["eur_try"] = e_r
        if u_r or e_r:
            st.success("TCMB USD/TRY ve EUR/TRY kurları güncellendi.")
        else:
            st.warning("TCMB bağlantısı kurulamadı; kurları yan kutulara elle girebilirsiniz.")
with rate_c2:
    usd_try = st.number_input("USD/TRY (1 USD kaç TL)", min_value=1.0, value=float(st.session_state.get("usd_try", 43.2036)), step=0.05, format="%.4f")
    st.session_state["usd_try"] = usd_try
with rate_c3:
    eur_try = st.number_input("EUR/TRY (1 EUR kaç TL)", min_value=1.0, value=float(st.session_state.get("eur_try", 50.7105)), step=0.05, format="%.4f")
    st.session_state["eur_try"] = eur_try
with rate_c4:
    home_mode = st.toggle("🏠 Home Serisi (En Uygun)", value=st.session_state.get("home_mode", False))
    st.session_state["home_mode"] = home_mode

up_l, up_r = st.columns(2)
with up_l:
    st.markdown(
        '<div class="b4b-card"><div class="b4b-card-title">📂 1. Ana Fiyat Listesi (Excel / CSV / PDF)</div><div class="b4b-card-desc">Katalog dosyanızı sürükleyip bırakın veya bilgisayarınızdan seçin.</div></div>',
        unsafe_allow_html=True,
    )
    catalog_file = st.file_uploader("Fiyat Listesi", type=("xlsx", "xls", "csv", "pdf"), label_visibility="collapsed", key="b4b_catalog")
    if catalog_file is not None:
        sig = f"{catalog_file.name}:{catalog_file.size}"
        if st.session_state.get("catalog_sig") != sig:
            st.session_state["catalog"] = parse_catalog_bytes(catalog_file.name, catalog_file.getvalue())
            st.session_state["catalog_sig"] = sig
            st.success(f"{len(st.session_state['catalog'])} katalog kalemi indekslendi.")

with up_r:
    st.markdown(
        '<div class="b4b-card"><div class="b4b-card-title">🛒 2. Müşteri / Bayi Fiyat Talebi</div><div class="b4b-card-desc">Excel, PDF veya ekran görüntüsü ekleyin ya da alttaki kutuya yazın.</div></div>',
        unsafe_allow_html=True,
    )
    req_files = st.file_uploader("Müşteri Talebi", type=("xlsx", "xls", "csv", "pdf", "png", "jpg", "jpeg"), accept_multiple_files=True, label_visibility="collapsed", key="b4b_reqs")
    req_text = st.text_area("El ile talep listesi (her satıra bir ürün):", height=72, placeholder="Örn: 60 adet 1x16A B tipi otomatik sigorta 4.5kA")

meta1, meta2, meta3, meta4, meta5 = st.columns((1.1, 1.0, 0.9, 0.7, 1.5))
with meta1:
    offer_no = st.text_input("📄 Teklif No", value=f"B4B-{pd.Timestamp.now().strftime('%Y%m%d')}-01")
with meta2:
    validity_note = st.text_input("⏳ Opsiyon", value="5 iş günü")
with meta3:
    default_isk = st.number_input("🏷️ İskonto (%)", min_value=0.0, max_value=100.0, value=0.0, step=1.0)
with meta4:
    kdv_pct = st.number_input("🧾 KDV (%)", min_value=0, max_value=100, value=20)
with meta5:
    st.write(" ")
    scan_clicked = st.button("⚡ Talepleri Tara ve Eşleştir", use_container_width=True)

if scan_clicked:
    cat = st.session_state.get("catalog", list())
    if not cat:
        st.error("Lütfen önce 1. kutuya ana fiyat listenizi yükleyin.")
    else:
        reqs = read_customer_requests(req_files, req_text)
        if not reqs:
            st.warning("Lütfen müşteri talep dosyası ekleyin veya metin kutusuna talep yazın.")
        else:
            m_list, u_list = match_requests(cat, reqs, default_isk, use_home_series=home_mode)
            st.session_state["matched_df"] = pd.DataFrame(m_list)
            st.session_state["unmatched_df"] = pd.DataFrame(u_list)
            st.rerun()

matched_df = st.session_state.get("matched_df", pd.DataFrame())
unmatched_df = st.session_state.get("unmatched_df", pd.DataFrame())
catalog = st.session_state.get("catalog", list())

if not matched_df.empty or not unmatched_df.empty or catalog:
    if not matched_df.empty:
        st.markdown(
            '<div class="b4b-card"><div class="b4b-card-title">✅ Eşleşen Kalemler ve Satır İçi Tip / Seri Yönetimi</div><div class="b4b-card-desc">Tabloda katalog kodunu, adedi veya iskontoyu elle değiştirebilir; aşağıdaki seçiciden aynı ürün grubuna toplu tip uygulayabilirsiniz.</div></div>',
            unsafe_allow_html=True,
        )

        row_labels = list(f"{i + 1}. {r['Ürün Kodu']} | {r['Ürün Açıklaması'][:46]}" for i, r in matched_df.iterrows())
        vc1, vc2, vc3, vc4 = st.columns((1.5, 1.3, 1.0, 1.2))
        with vc1:
            sel_idx = st.selectbox("Düzenlenecek Satır", range(len(row_labels)), format_func=lambda i: row_labels[i])
        sel_row = matched_df.iloc[sel_idx]
        sel_group = sel_row["Ana Grup"]
        group_variants = sorted({c["varyant"] for c in catalog if c["ana_grup"] == sel_group and c["varyant"]})
        if not group_variants:
            group_variants = list((sel_row["Tip / Varyant"],))
        cur_v_idx = group_variants.index(sel_row["Tip / Varyant"]) if sel_row["Tip / Varyant"] in group_variants else 0

        with vc2:
            chosen_var = st.selectbox("Tip / Varyant / Kutup / Boy", group_variants, index=cur_v_idx)

        def swap_row_variant(df_in, idx_r, target_var):
            r0 = df_in.iloc[idx_r]
            g0 = r0["Ana Grup"]
            amp0 = extract_amper_or_range(f"{r0['Talep Edilen']} {r0['Ürün Açıklaması']}", g0)
            pole0 = extract_poles(r0["Talep Edilen"])
            candidates = list(c for c in catalog if c["ana_grup"] == g0 and c["varyant"] == target_var and not c["fiyat_eksik"])
            if not candidates:
                candidates = list(c for c in catalog if c["ana_grup"] == g0 and c["varyant"] == target_var)
            if not candidates:
                return df_in
            if pole0 and g0 not in ("KONTAKTOR", "TERMIK_ROLE"):
                p_c = list(c for c in candidates if c["kutup"] == pole0)
                if p_c:
                    candidates = p_c
            if amp0 is not None:
                a_c = list(c for c in candidates if c["amper"] == amp0)
                if a_c:
                    candidates = a_c
            candidates.sort(key=lambda c: c["fiyat"] if c["fiyat"] > 0 else 999999)
            picked = next(iter(candidates))
            df_in.at[df_in.index[idx_r], "Ürün Kodu"] = picked["kod"]
            df_in.at[df_in.index[idx_r], "Ürün Açıklaması"] = picked["ad"]
            df_in.at[df_in.index[idx_r], "Tip / Varyant"] = picked["varyant"]
            df_in.at[df_in.index[idx_r], "Para Birimi"] = picked["para_birimi"]
            df_in.at[df_in.index[idx_r], "Liste Fiyatı"] = float(picked["fiyat"])
            return df_in

        with vc3:
            st.write(" ")
            if st.button("Bu Satıra Uygula", use_container_width=True):
                st.session_state["matched_df"] = swap_row_variant(matched_df.copy(), sel_idx, chosen_var)
                st.rerun()
        with vc4:
            st.write(" ")
            if st.button("Aynı Ürün Grubunun Tümüne Uygula", use_container_width=True):
                upd = matched_df.copy()
                for i_r in range(len(upd)):
                    if upd.iloc[i_r]["Ana Grup"] == sel_group:
                        upd = swap_row_variant(upd, i_r, chosen_var)
                st.session_state["matched_df"] = upd
                st.rerun()

        edited_matched = st.data_editor(matched_df, num_rows="dynamic", use_container_width=True, key="editor_matched")
        st.session_state["matched_df"] = edited_matched
        matched_df = edited_matched

    if catalog:
        with st.expander("➕ Satır Ekle (Ayırıcı İfadelerle Canlı Ürün Önerisi)"):
            query = st.text_input("Ürün adı, amper, kutup veya katalog kodu yazın:", placeholder="Örn: 3P 40A 6kA veya FVS 250A veya Pako 1-0-2")
            if query.strip():
                nq = norm_text(query)
                scored = sorted(catalog, key=lambda c: fuzz.token_set_ratio(nq, c["arama"]), reverse=True)[:12]
                opts = list(f"{c['kod']} | {c['ad']} ({c['fiyat']:.2f} {c['para_birimi']})" for c in scored)
                picked_label = st.selectbox("Önerilen Ürünler (tıklayıp seçin):", opts)
                picked_item = scored[opts.index(picked_label)]

                extra_vars = sorted({c["varyant"] for c in catalog if c["ana_grup"] == picked_item["ana_grup"]})
                ac1, ac2, ac3 = st.columns((1.5, 0.8, 1.0))
                with ac1:
                    chosen_ext_var = st.selectbox(
                        "Tip / Varyant Seçimi (Eksik Özellik Tamamlama):",
                        extra_vars,
                        index=extra_vars.index(picked_item["varyant"]) if picked_item["varyant"] in extra_vars else 0,
                    )
                with ac2:
                    add_qty = st.number_input("Adet", min_value=1, value=1, key="add_line_qty")
                with ac3:
                    st.write(" ")
                    if st.button("Satırı Teklife Ekle", use_container_width=True):
                        same_v = list(
                            c
                            for c in catalog
                            if c["ana_grup"] == picked_item["ana_grup"]
                            and c["varyant"] == chosen_ext_var
                            and c["amper"] == picked_item["amper"]
                        )
                        final_it = next(iter(same_v)) if same_v else picked_item
                        new_row = {
                            "Talep Edilen": query,
                            "Ürün Kodu": final_it["kod"],
                            "Ürün Açıklaması": final_it["ad"],
                            "Ana Grup": final_it["ana_grup"],
                            "Tip / Varyant": final_it["varyant"],
                            "Adet": int(add_qty),
                            "Para Birimi": final_it["para_birimi"],
                            "Liste Fiyatı": float(final_it["fiyat"]),
                            "İskonto (%)": float(default_isk),
                        }
                        st.session_state["matched_df"] = pd.concat([matched_df, pd.DataFrame((new_row,))], ignore_index=True)
                        st.rerun()

    st.markdown(
        '<div class="b4b-card"><div class="b4b-card-title">⚠️ Eşleşmeyen, Çelişkide Kalan veya "Fiyat İsteğiniz" Olan Ürünler (Elle Giriş)</div><div class="b4b-card-desc">Buraya elle girdiğiniz liste fiyatlarına seçtiğiniz iskonto otomatik uygulanır ve teklif oluşturulduğunda antetli forma dahil edilir.</div></div>',
        unsafe_allow_html=True,
    )
    if unmatched_df.empty:
        unmatched_df = pd.DataFrame(columns=("Talep Edilen", "Ürün Kodu", "Ürün Açıklaması", "Adet", "Para Birimi", "Liste Fiyatı", "İskonto (%)", "Sebep"))
    edited_unmatched = st.data_editor(unmatched_df, num_rows="dynamic", use_container_width=True, key="editor_unmatched")
    st.session_state["unmatched_df"] = edited_unmatched
    unmatched_df = edited_unmatched

    combined_rows = list()
    for _, r in matched_df.iterrows():
        if str(r.get("Ürün Açıklaması", "")).strip():
            combined_rows.append(r.to_dict())
    for _, r in unmatched_df.iterrows():
        if str(r.get("Ürün Açıklaması", "")).strip() or str(r.get("Talep Edilen", "")).strip():
            combined_rows.append({
                "Ürün Kodu": r.get("Ürün Kodu") or "-",
                "Ürün Açıklaması": r.get("Ürün Açıklaması") or r.get("Talep Edilen"),
                "Adet": int(r.get("Adet") or 1),
                "Para Birimi": r.get("Para Birimi") or "USD",
                "Liste Fiyatı": float(r.get("Liste Fiyatı") or 0.0),
                "İskonto (%)": float(r.get("İskonto (%)") if pd.notna(r.get("İskonto (%)")) else default_isk),
            })

    if combined_rows:
        df_offer = pd.DataFrame(combined_rows)
        usd_sub, eur_sub = 0.0, 0.0
        for _, r in df_offer.iterrows():
            net_line = float(r["Liste Fiyatı"]) * (1.0 - float(r["İskonto (%)"]) / 100.0) * int(r["Adet"])
            if str(r["Para Birimi"]).upper() == "EUR":
                eur_sub += net_line
            else:
                usd_sub += net_line

        k1, k2, k3, k4 = st.columns(4)
        with k1:
            st.markdown(f'<div class="b4b-kpi"><div class="b4b-kpi-lbl">Toplam Kalem</div><div class="b4b-kpi-val">{len(df_offer)} Kalem</div></div>', unsafe_allow_html=True)
        with k2:
            st.markdown(f'<div class="b4b-kpi"><div class="b4b-kpi-lbl">USD Toplam (KDV Hariç)</div><div class="b4b-kpi-val">{usd_sub:,.2f} USD</div></div>', unsafe_allow_html=True)
        with k3:
            st.markdown(f'<div class="b4b-kpi"><div class="b4b-kpi-lbl">EUR Toplam (KDV Hariç)</div><div class="b4b-kpi-val">{eur_sub:,.2f} EUR</div></div>', unsafe_allow_html=True)
        with k4:
            tl_equiv = (usd_sub * usd_try + eur_sub * eur_try) * (1.0 + kdv_pct / 100.0)
            st.markdown(f'<div class="b4b-kpi" style="border-left-color:#059669;"><div class="b4b-kpi-lbl">TL Karşılığı (KDV Dahil)</div><div class="b4b-kpi-val" style="color:#059669;">{tl_equiv:,.2f} TL</div></div>', unsafe_allow_html=True)

        payment_note = st.text_area("💳 Ödeme Yöntemi ve Teklif Şartları", placeholder="Örn: %50 siparişte peşin, kalanı teslimatta Havale/EFT. Fiyatlarımıza KDV dahil değildir.")

        logo_b = st.session_state.get("logo_bytes")
        xlsx_data = build_excel(df_offer, seller_info, buyer_info, offer_no, validity_note, payment_note, kdv_pct, logo_b, accent_color)
        pdf_data = build_pdf(df_offer, seller_info, buyer_info, offer_no, validity_note, payment_note, kdv_pct, logo_b, accent_color)

        b1, b2, b3 = st.columns(3)
        with b1:
            st.download_button(
                "📥 Antetli Teklifi Excel İndir",
                data=xlsx_data,
                file_name=f"{offer_no}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with b2:
            st.download_button(
                "📄 Antetli Teklifi PDF İndir",
                data=pdf_data,
                file_name=f"{offer_no}.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        with b3:
            wp_text = urllib.parse.quote(
                f"B4B Fiyat Teklifi ({offer_no})\nUSD Ara Toplam: {usd_sub:,.2f} USD + KDV\nEUR Ara Toplam: {eur_sub:,.2f} EUR + KDV\nÖdeme: {payment_note or 'Belirtilmedi'}"
            )
            st.link_button("📲 WhatsApp ile Paylaş", url=f"https://wa.me{buyer_phone.strip()}?text={wp_text}", use_container_width=True)

st.divider()
st.markdown("### 🤖 B4B Asistan Sohbeti")
if not unmatched_df.empty:
    eksik_adlar = ", ".join(str(x) for x in unmatched_df["Talep Edilen"].dropna().tolist()[:5])
    st.info(f"Şu kalemlerde fiyat veya kesin eşleşme için onayınız gerekiyor: **{eksik_adlar}**. Yukarıdaki kutudan liste fiyatını elle girebilir veya aşağıdan bana sorabilirsiniz.")

user_msg = st.chat_input("Asistana ürün sorun veya eşleşme hakkında konuşun...")
if user_msg:
    with st.chat_message("user"):
        st.write(user_msg)
    with st.chat_message("assistant"):
        if gemini_key.strip():
            try:
                from google import genai

                client = genai.Client(api_key=gemini_key.strip())
                ozet_katalog = "\n".join(f"{c['kod']} | {c['ad']} | {c['fiyat']} {c['para_birimi']}" for c in catalog[:120])
                ans = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=f"Sen B4B elektrik malzemesi teklif asistanısın. Kısa ve net Türkçe yanıt ver. Eksik teknik bilgi (kutup, bobin voltajı, kA, mA, tip) varsa kullanıcıya sor.\nKatalog örneği:\n{ozet_katalog}\nKullanıcı: {user_msg}",
                )
                st.write(ans.text)
            except Exception as exc:
                st.warning(f"Yapay zeka bağlantısında hata oluştu: {exc}")
        else:
            nq = norm_text(user_msg)
            top3 = sorted(catalog, key=lambda c: fuzz.token_set_ratio(nq, c["arama"]), reverse=True)[:3]
            if top3:
                st.write("Katalogda en yakın bulduğum seçenekler (kutup, tip veya bobin voltajını yazarsanız daraltabilirim):")
                for t in top3:
                    fiyat_yazi = "Fiyat İsteğiniz" if t["fiyat_eksik"] else f"{t['fiyat']:,.2f} {t['para_birimi']}"
                    st.write(f"- `{t['kod']}` — {t['ad']} (**{fiyat_yazi}**)")
            else:
                st.write("Önce 1. kutuya fiyat listenizi yüklediğinizde katalog üzerinden doğrudan arama yapıp eksik özellikleri size sorabilirim.")

