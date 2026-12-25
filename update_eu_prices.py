#!/usr/bin/env python3
"""
Lädt das offizielle EU Weekly Oil Bulletin (Preise inkl. Steuern) der Europäischen Kommission
und erzeugt daraus die eu-prices.json für TankRadar Pro EU.
Unterstützt sowohl die wöchentliche Einzel-Tabelle (Länder als Zeilen)
als auch die historische Zeitreihe (Länder als Spalten).
"""

import json
import re
import io
from datetime import datetime, timezone
import requests
import openpyxl

BULLETIN_PAGE = "https://energy.ec.europa.eu/data-and-analysis/weekly-oil-bulletin_en"
FALLBACK_XLSX_URL = "https://energy.ec.europa.eu/document/download/906e60ca-8b6a-44e7-8589-652854d2fd3f_en"

COUNTRY_META = {
    "DE": {"flag": "🇩🇪", "name": "Deutschland", "live": "de"},
    "AT": {"flag": "🇦🇹", "name": "Österreich", "live": "at"},
    "FR": {"flag": "🇫🇷", "name": "Frankreich", "live": "fr"},
    "ES": {"flag": "🇪🇸", "name": "Spanien", "live": "es"},
    "CZ": {"flag": "🇨🇿", "name": "Tschechien", "live": "cz"},
    "PL": {"flag": "🇵🇱", "name": "Polen", "live": None},
    "LU": {"flag": "🇱🇺", "name": "Luxemburg", "live": None},
    "NL": {"flag": "🇳🇱", "name": "Niederlande", "live": None},
    "BE": {"flag": "🇧🇪", "name": "Belgien", "live": None},
    "DK": {"flag": "🇩🇰", "name": "Dänemark", "live": None},
    "IT": {"flag": "🇮🇹", "name": "Italien", "live": None},
    "SI": {"flag": "🇸🇮", "name": "Slowenien", "live": None},
    "HR": {"flag": "🇭🇷", "name": "Kroatien", "live": None},
    "HU": {"flag": "🇭🇺", "name": "Ungarn", "live": None},
    "SK": {"flag": "🇸🇰", "name": "Slowakei", "live": None},
    "PT": {"flag": "🇵🇹", "name": "Portugal", "live": None},
    "SE": {"flag": "🇸🇪", "name": "Schweden", "live": None},
    "FI": {"flag": "🇫🇮", "name": "Finnland", "live": None},
    "IE": {"flag": "🇮🇪", "name": "Irland", "live": None},
    "GR": {"flag": "🇬🇷", "name": "Griechenland", "live": None},
    "EL": {"flag": "🇬🇷", "name": "Griechenland", "live": None},
    "BG": {"flag": "🇧🇬", "name": "Bulgarien", "live": None},
    "RO": {"flag": "🇷🇴", "name": "Rumänien", "live": None},
    "EE": {"flag": "🇪🇪", "name": "Estland", "live": None},
    "LV": {"flag": "🇱🇻", "name": "Lettland", "live": None},
    "LT": {"flag": "🇱🇹", "name": "Litauen", "live": None},
    "CY": {"flag": "🇨🇾", "name": "Zypern", "live": None},
    "MT": {"flag": "🇲🇹", "name": "Malta", "live": None},
}

# Zuordnung englischer / amtlicher EU-Ländernamen -> ISO-Code
NAME_TO_CODE = {
    "germany": "DE", "deutschland": "DE",
    "austria": "AT", "österreich": "AT",
    "france": "FR", "frankreich": "FR",
    "spain": "ES", "spanien": "ES",
    "czechia": "CZ", "czech republic": "CZ", "tschechien": "CZ",
    "poland": "PL", "polen": "PL",
    "luxembourg": "LU", "luxemburg": "LU",
    "netherlands": "NL", "the netherlands": "NL", "niederlande": "NL",
    "belgium": "BE", "belgien": "BE",
    "denmark": "DK", "dänemark": "DK",
    "italy": "IT", "italien": "IT",
    "slovenia": "SI", "slowenien": "SI",
    "croatia": "HR", "kroatien": "HR",
    "hungary": "HU", "ungarn": "HU",
    "slovakia": "SK", "slovak republic": "SK", "slowakei": "SK",
    "portugal": "PT",
    "sweden": "SE", "schweden": "SE",
    "finland": "FI", "finnland": "FI",
    "ireland": "IE", "irland": "IE",
    "greece": "GR", "griechenland": "GR",
    "bulgaria": "BG", "bulgarien": "BG",
    "romania": "RO", "rumänien": "RO",
    "estonia": "EE", "estland": "EE",
    "latvia": "LV", "lettland": "LV",
    "lithuania": "LT", "litauen": "LT",
    "cyprus": "CY", "zypern": "CY",
    "malta": "MT",
}

HEADERS = {
    "User-Agent": "TankRadar-Pro-EU-Updater/1.1 (+https://github.com)"
}


def find_latest_xlsx_url() -> str:
    """Sucht auf der EU-Seite nach dem aktuellen Download-Link für 'Prices with taxes'."""
    try:
        resp = requests.get(BULLETIN_PAGE, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        html = resp.text
        matches = re.findall(r'href="([^"]*document/download/[^"]+)"', html, flags=re.IGNORECASE)
        for m in matches:
            url = m if m.startswith("http") else f"https://energy.ec.europa.eu{m}"
            head = requests.head(url, headers=HEADERS, allow_redirects=True, timeout=15)
            ctype = head.headers.get("Content-Type", "").lower()
            cdisp = head.headers.get("Content-Disposition", "").lower()
            if "spreadsheet" in ctype or "excel" in ctype or ".xlsx" in cdisp or ".xlsx" in url.lower():
                if any(k in (cdisp + url.lower()) for k in ("with_tax", "with-tax", "with%20tax", "prices_with_tax", "bulletin")):
                    return url
    except Exception as exc:
        print(f"Hinweis: Automatische Link-Suche fehlgeschlagen ({exc}), nutze Fallback-URL.")
    return FALLBACK_XLSX_URL


def parse_number(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "").replace(" ", "")
    # Komma als Dezimaltrennzeichen (z. B. 1.750,50 -> 1750.50 oder 1,75 -> 1.75)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def resolve_country_code(raw) -> str | None:
    if not isinstance(raw, str):
        return None
    cleaned = re.sub(r"\s*\(.*?\)", "", raw).strip()
    upper = cleaned.upper()
    if upper in COUNTRY_META:
        return "GR" if upper == "EL" else upper
    low = cleaned.lower()
    if low in NAME_TO_CODE:
        return NAME_TO_CODE[low]
    # Teilübereinstimmung (z. B. "Germany (DE)" oder "BE - Belgium")
    for name, code in NAME_TO_CODE.items():
        if re.search(rf"\b{re.escape(name)}\b", low):
            return code
    return None


def extract_date_from_url_or_sheet(url: str, sheet) -> str:
    # 1. Datum aus Dateiname/URL (z. B. 2026-09-21)
    m = re.search(r"(20\d{2})[-_](\d{2})[-_](\d{2})", url)
    if m:
        return f"{m.group(3)}.{m.group(2)}.{m.group(1)}"
    # 2. Datum in den ersten 10 Zeilen des Tabellenblatts suchen
    for r_idx in range(1, min(12, sheet.max_row + 1)):
        for c_idx in range(1, min(10, sheet.max_column + 1)):
            val = sheet.cell(r_idx, c_idx).value
            if isinstance(val, datetime):
                return val.strftime("%d.%m.%Y")
            if isinstance(val, str):
                m2 = re.search(r"(\d{2})/(\d{2})/(20\d{2})", val)
                if m2:
                    return f"{m2.group(1)}.{m2.group(2)}.{m2.group(3)}"
                m3 = re.search(r"(20\d{2})-(\d{2})-(\d{2})", val)
                if m3:
                    return f"{m3.group(3)}.{m3.group(2)}.{m3.group(1)}"
    return datetime.now(timezone.utc).strftime("%d.%m.%Y")


def try_extract_weekly_rows(wb, url: str):
    """Format A: Wöchentliche Tabelle (Länder = Zeilen, Kraftstoffe = Spalten)."""
    for sheet in wb.worksheets:
        e5_col = None
        diesel_col = None
        header_row = None

        for r_idx in range(1, min(25, sheet.max_row + 1)):
            cur_e5 = None
            cur_diesel = None
            for c_idx in range(1, min(25, sheet.max_column + 1)):
                val = sheet.cell(r_idx, c_idx).value
                if not isinstance(val, str):
                    continue
                low = val.lower().replace("\n", " ")
                if ("euro-super" in low or "euro super" in low or "super 95" in low or "euro95" in low) and cur_e5 is None:
                    cur_e5 = c_idx
                elif ("automotive gas oil" in low or ("gas oil" in low and "heating" not in low) or "diesel" in low) and cur_diesel is None:
                    cur_diesel = c_idx
            if cur_e5 and cur_diesel:
                header_row = r_idx
                e5_col = cur_e5
                diesel_col = cur_diesel
                break

        if not header_row:
            continue

        countries = []
        seen = set()
        for r_idx in range(header_row + 1, sheet.max_row + 1):
            # Suche Ländername/Code in den ersten 3 Spalten
            cc = None
            for c_idx in range(1, 4):
                cc = resolve_country_code(sheet.cell(r_idx, c_idx).value)
                if cc:
                    break
            if not cc or cc in seen or cc not in COUNTRY_META:
                continue

            raw_e5 = parse_number(sheet.cell(r_idx, e5_col).value)
            raw_diesel = parse_number(sheet.cell(r_idx, diesel_col).value)
            if raw_e5 is None or raw_diesel is None:
                continue

            e5 = round(raw_e5 / 1000.0, 3) if raw_e5 > 20 else round(raw_e5, 3)
            diesel = round(raw_diesel / 1000.0, 3) if raw_diesel > 20 else round(raw_diesel, 3)
            meta = COUNTRY_META[cc]
            countries.append({
                "code": cc,
                "flag": meta["flag"],
                "name": meta["name"],
                "e5": e5,
                "diesel": diesel,
                "live": meta["live"]
            })
            seen.add(cc)

        if len(countries) >= 20:
            updated_str = extract_date_from_url_or_sheet(url, sheet)
            return countries, updated_str
    return None, None


def try_extract_history_columns(wb):
    """Format B: Historische Zeitreihe (Länder = Spalten wie DE_price_with_tax_euro95)."""
    for sheet in wb.worksheets:
        header_row_idx = None
        col_map = {}
        for r_idx in range(1, min(25, sheet.max_row + 1)):
            found = {}
            for c_idx in range(1, sheet.max_column + 1):
                raw = sheet.cell(r_idx, c_idx).value
                if not isinstance(raw, str):
                    continue
                m = re.match(r"^([A-Z]{2})_.*?(euro95|95|diesel)", raw.strip(), flags=re.IGNORECASE)
                if m:
                    cc = m.group(1).upper()
                    fuel = "e5" if "95" in m.group(2).lower() else "diesel"
                    found.setdefault(cc, {})[fuel] = c_idx
            if len(found) >= 15:
                header_row_idx = r_idx
                col_map = found
                break

        if not header_row_idx:
            continue

        best_date = None
        best_row_idx = None
        for r_idx in range(header_row_idx + 1, sheet.max_row + 1):
            dt_val = sheet.cell(r_idx, 1).value
            if isinstance(dt_val, datetime):
                if best_date is None or dt_val > best_date:
                    best_date = dt_val
                    best_row_idx = r_idx
            elif isinstance(dt_val, str) and re.search(r"20\d{2}", dt_val) and best_row_idx is None:
                best_row_idx = r_idx

        if best_row_idx is None:
            continue

        countries = []
        seen = set()
        for cc, cols in col_map.items():
            if cc not in COUNTRY_META:
                continue
            norm_cc = "GR" if cc == "EL" else cc
            if norm_cc in seen:
                continue
            raw_e5 = parse_number(sheet.cell(best_row_idx, cols["e5"]).value) if "e5" in cols else None
            raw_diesel = parse_number(sheet.cell(best_row_idx, cols["diesel"]).value) if "diesel" in cols else None
            if raw_e5 is None or raw_diesel is None:
                continue
            e5 = round(raw_e5 / 1000.0, 3) if raw_e5 > 20 else round(raw_e5, 3)
            diesel = round(raw_diesel / 1000.0, 3) if raw_diesel > 20 else round(raw_diesel, 3)
            meta = COUNTRY_META[cc]
            countries.append({
                "code": norm_cc,
                "flag": meta["flag"],
                "name": meta["name"],
                "e5": e5,
                "diesel": diesel,
                "live": meta["live"]
            })
            seen.add(norm_cc)

        if len(countries) >= 20:
            updated_str = best_date.strftime("%d.%m.%Y") if isinstance(best_date, datetime) else datetime.now(timezone.utc).strftime("%d.%m.%Y")
            return countries, updated_str
    return None, None


def extract_prices(xlsx_bytes: bytes, url: str):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    countries, updated_str = try_extract_weekly_rows(wb, url)
    if not countries:
        countries, updated_str = try_extract_history_columns(wb)
    if not countries:
        raise RuntimeError("Konnte weder die Wochen- noch die Historien-Tabelle im EU-Excel erkennen.")

    priority = {"DE": 0, "AT": 1, "FR": 2, "ES": 3, "CZ": 4}
    countries.sort(key=lambda x: (priority.get(x["code"], 99), x["name"]))

    return {
        "updated": updated_str,
        "source": "EU Weekly Oil Bulletin (Europäische Kommission)",
        "countries": countries
    }


def main():
    url = find_latest_xlsx_url()
    print(f"Lade EU Weekly Oil Bulletin von: {url}")
    resp = requests.get(url, headers=HEADERS, timeout=45)
    resp.raise_for_status()
    result = extract_prices(resp.content, url)
    with open("eu-prices.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"Erfolgreich gespeichert: eu-prices.json ({len(result['countries'])} Länder, Stand: {result['updated']})")


if __name__ == "__main__":
    main()
