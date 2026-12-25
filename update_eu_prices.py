#!/usr/bin/env python3
"""
Lädt das offizielle EU Weekly Oil Bulletin (Preise inkl. Steuern) der Europäischen Kommission
und erzeugt daraus die eu-prices.json für TankRadar Pro EU.
"""

import json
import re
import io
from datetime import datetime, timezone
import requests
import openpyxl

BULLETIN_PAGE = "https://energy.ec.europa.eu/data-and-analysis/weekly-oil-bulletin_en"
# Direkter Fallback-Link zur offiziellen XLSX-Datei ("Prices with taxes")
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
    "EL": {"flag": "🇬🇷", "name": "Griechenland", "live": None},  # EU nutzt oft EL statt GR
    "BG": {"flag": "🇧🇬", "name": "Bulgarien", "live": None},
    "RO": {"flag": "🇷🇴", "name": "Rumänien", "live": None},
    "EE": {"flag": "🇪🇪", "name": "Estland", "live": None},
    "LV": {"flag": "🇱🇻", "name": "Lettland", "live": None},
    "LT": {"flag": "🇱🇹", "name": "Litauen", "live": None},
    "CY": {"flag": "🇨🇾", "name": "Zypern", "live": None},
    "MT": {"flag": "🇲🇹", "name": "Malta", "live": None},
}

HEADERS = {
    "User-Agent": "TankRadar-Pro-EU-Updater/1.0 (+https://github.com)"
}


def find_latest_xlsx_url() -> str:
    """Sucht auf der EU-Seite nach dem aktuellen Download-Link für 'Prices with taxes'."""
    try:
        resp = requests.get(BULLETIN_PAGE, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        html = resp.text
        # Suche nach Download-Links, die auf das aktuelle Oil Bulletin mit Steuern verweisen
        matches = re.findall(r'href="([^"]*document/download/[^"]+)"', html, flags=re.IGNORECASE)
        for m in matches:
            url = m if m.startswith("http") else f"https://energy.ec.europa.eu{m}"
            # Prüfe grob, ob es sich um eine Excel-Datei handelt
            head = requests.head(url, headers=HEADERS, allow_redirects=True, timeout=15)
            ctype = head.headers.get("Content-Type", "").lower()
            cdisp = head.headers.get("Content-Disposition", "").lower()
            if "spreadsheet" in ctype or "excel" in ctype or ".xlsx" in cdisp:
                if "with_taxes" in cdisp or "with-taxes" in cdisp or "prices_with_taxes" in cdisp or "bulletin" in cdisp:
                    return url
    except Exception as exc:
        print(f"Hinweis: Automatische Link-Suche fehlgeschlagen ({exc}), nutze Fallback-URL.")
    return FALLBACK_XLSX_URL


def parse_number(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", ".").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        return None


def extract_prices(xlsx_bytes: bytes):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    # Bevorzuge das Tabellenblatt 'Prices with taxes', sonst erstes Blatt
    sheet = None
    for name in wb.sheetnames:
        if "with taxes" in name.lower():
            sheet = wb[name]
            break
    if sheet is None:
        sheet = wb.active

    # Suche Header-Zeile mit Spalten wie AT_price_with_tax_euro95 oder DE_price_with_tax_diesel
    header_row_idx = None
    col_map = {}  # { "DE": {"e5": col_idx, "diesel": col_idx} }

    for r_idx in range(1, min(25, sheet.max_row + 1)):
        row_vals = [sheet.cell(r_idx, c).value for c in range(1, sheet.max_column + 1)]
        found = {}
        for c_idx, raw in enumerate(row_vals, start=1):
            if not isinstance(raw, str):
                continue
            txt = raw.strip()
            # Typisches EU-Spaltenformat: "DE_price_with_tax_euro95" / "DE_price_with_tax_diesel"
            m = re.match(r"^([A-Z]{2})_.*?(euro95|95|diesel)", txt, flags=re.IGNORECASE)
            if m:
                cc = m.group(1).upper()
                fuel = "e5" if "95" in m.group(2).lower() else "diesel"
                found.setdefault(cc, {})[fuel] = c_idx
        if len(found) >= 15:
            header_row_idx = r_idx
            col_map = found
            break

    if not header_row_idx:
        raise RuntimeError("Konnte die Länder-Spalten im EU-Excel nicht erkennen.")

    # Die aktuellste Woche steht im EU Weekly Oil Bulletin direkt in der ersten Datenzeile unter dem Header
    # (oder in der letzten nicht-leeren Zeile – wir prüfen das Datum in Spalte 1).
    best_date = None
    best_row_idx = None
    for r_idx in range(header_row_idx + 1, sheet.max_row + 1):
        dt_val = sheet.cell(r_idx, 1).value
        if isinstance(dt_val, datetime):
            if best_date is None or dt_val > best_date:
                best_date = dt_val
                best_row_idx = r_idx
        elif isinstance(dt_val, str) and re.search(r"20\d{2}", dt_val):
            # Falls Datum als String vorliegt, nimm die erste gefundene Zeile als Fallback
            if best_row_idx is None:
                best_row_idx = r_idx

    if best_row_idx is None:
        raise RuntimeError("Keine gültige Datenzeile im EU-Excel gefunden.")

    countries = []
    seen_codes = set()
    for cc, cols in col_map.items():
        if cc not in COUNTRY_META:
            continue
        norm_cc = "GR" if cc == "EL" else cc
        if norm_cc in seen_codes:
            continue
        raw_e5 = parse_number(sheet.cell(best_row_idx, cols["e5"]).value) if "e5" in cols else None
        raw_diesel = parse_number(sheet.cell(best_row_idx, cols["diesel"]).value) if "diesel" in cols else None
        if raw_e5 is None or raw_diesel is None:
            continue
        # EU Oil Bulletin gibt Preise in EUR pro 1.000 Liter an -> durch 1000 teilen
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
        seen_codes.add(norm_cc)

    if len(countries) < 20:
        raise RuntimeError(f"Zu wenige Länder extrahiert ({len(countries)}).")

    # Sortiere DE, AT, FR, ES, CZ nach oben, Rest alphabetisch
    priority = {"DE": 0, "AT": 1, "FR": 2, "ES": 3, "CZ": 4}
    countries.sort(key=lambda x: (priority.get(x["code"], 99), x["name"]))

    updated_str = best_date.strftime("%d.%m.%Y") if isinstance(best_date, datetime) else datetime.now(timezone.utc).strftime("%d.%m.%Y")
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
    result = extract_prices(resp.content)
    with open("eu-prices.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(f"Erfolgreich gespeichert: eu-prices.json ({len(result['countries'])} Länder, Stand: {result['updated']})")


if __name__ == "__main__":
    main()
