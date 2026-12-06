#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VDM Prijslijst Studio — Week- & Ritplanner Engine (Dynamics 365 F&O + route-optimizer)
100% pure Python stdlib (geen externe pip-pakketten nodig op Mac & Windows HP EliteBook).

Functionaliteit:
  - Scant confidential/weekplanning/ voor Dynamics F&O backorder-Excels (los per klant én verzamel-Excel)
  - Groepeert automatisch per Leveringsnaam met lading-samenvatting (orders, stuks, poorten/palen, KL-status)
  - Beheert het VDM Leveringsadresboek (Dynamics Excel/CSV import + inline bewerking + aliassen + vaste sluitingsdagen)
  - Koppelt via HTTP JSON (strikte SSL + optionele X-API-Key) aan DISPATCH // ROUTE (/api/weekplan/*)
  - Ondersteunt 1-klik JSON export/import voor offline uitwisseling
  - Stuurt een klant rechtstreeks door naar de Pakbon/Picklijst-tab
  - Genereert haarscherpe pure-Python vector-PDF Weekplanning + Chauffeursritbladen
"""

import csv
import datetime
import io
import json
import os
import re
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
import zipfile

from vdm_engine import BASE_DIR, RAW_DIR, OUT_DIR, load_config_json
import pakbon_engine

# ==============================================================================
# PADEN & STANDAARDCONFIGURATIE (100% binnen confidential/)
# ==============================================================================

WEEKPLAN_DROP_DIR = os.path.join(RAW_DIR, "weekplanning")
WEEKPLAN_OUT_DIR = os.path.join(OUT_DIR, "05_Weekplanning")
DATA_DIR = os.path.join(RAW_DIR, "data")
ADDRESS_BOOK_PATH = os.path.join(DATA_DIR, "leveringsadressen.json")
WEEKPLAN_STATE_PATH = os.path.join(DATA_DIR, "weekplan_state.json")
API_SECRET_PATH = os.path.join(DATA_DIR, "route_optimizer_key.json")

DAY_NAMES_NL = {1: "Maandag", 2: "Dinsdag", 3: "Woensdag", 4: "Donderdag", 5: "Vrijdag"}
DAY_SHORT_NL = {1: "Ma", 2: "Di", 3: "Wo", 4: "Do", 5: "Vr"}
DAY_COLORS_HEX = {
    1: "1B5E20",
    2: "0284C7",
    3: "7C3AED",
    4: "D97706",
    5: "DC2626",
}

DEFAULT_SETTINGS = {
    "api_url": "http://127.0.0.1:8104",
    "depot": {
        "name": "Vandermaesen NV",
        "address": "Hulsterweg 19",
        "zipcode": "3980",
        "city": "Tessenderlo-Ham",
        "country": "BE",
        "lat": 51.0695,
        "lng": 5.0875,
    },
    "params": {
        "truck_capacity": 6,
        "active_days": [1, 2, 3, 4, 5],
        "allow_reload": True,
        "reload_minutes": 45,
        "earliest_depart_min": 240,       # 04:00
        "preferred_depart_min": 360,      # 06:00
        "latest_depart_min": 540,         # 09:00
        "latest_return_min": 1140,        # 19:00
        "base_unload_min": 30,
        "per_unit_unload_min": 0,
        # EU 561/2006
        "max_daily_drive_min": 540,       # 9u
        "allow_extended_drive_10h": False,
        "extended_drive_min": 600,        # 10u (max 2x/week)
        "break_after_drive_min": 270,     # 4u30
        "break_duration_min": 45,         # 45m
        "min_daily_rest_min": 660,        # 11u
        "allow_reduced_rest_9h": False,
        "reduced_rest_min": 540,          # 9u (max 3x/week)
        "normal_max_spread_min": 780,     # 13u
        "reduced_max_spread_min": 900,    # 15u (04:00-19:00)
        "km_cost": 0.55,
        "hour_cost": 45.0,
        "time_limit_ms": 3500,
        "include_geometry": True,
    },
}


def ensure_weekplan_dirs():
    os.makedirs(WEEKPLAN_DROP_DIR, exist_ok=True)
    os.makedirs(WEEKPLAN_OUT_DIR, exist_ok=True)
    os.makedirs(DATA_DIR, exist_ok=True)


def _norm_key(text):
    s = re.sub(r"[^a-z0-9]+", " ", str(text or "").lower()).strip()
    return s


def _slug_id(text):
    s = re.sub(r"[^A-Za-z0-9]+", "_", str(text or "").strip()).strip("_").upper()
    return s[:48] or "KLANT"


# ==============================================================================
# API-SLEUTEL (VEILIGE LOKALE OPSLAG BUITEN GIT, CHMOD 600)
# ==============================================================================

def load_api_key():
    env_key = os.environ.get("ROUTE_OPTIMIZER_API_KEY", "").strip()
    if env_key:
        return env_key
    if os.path.isfile(API_SECRET_PATH):
        try:
            with open(API_SECRET_PATH, "r", encoding="utf-8") as f:
                return str((json.load(f) or {}).get("api_key") or "").strip()
        except Exception:
            return ""
    return ""


def save_api_key(key_value):
    ensure_weekplan_dirs()
    val = str(key_value or "").strip()
    if not val:
        if os.path.isfile(API_SECRET_PATH):
            os.remove(API_SECRET_PATH)
        return
    with open(API_SECRET_PATH, "w", encoding="utf-8") as f:
        json.dump({"api_key": val}, f)
    try:
        os.chmod(API_SECRET_PATH, 0o600)
    except OSError:
        pass


def mask_api_key(val):
    if not val:
        return ""
    if len(val) <= 8:
        return "••••"
    return f"{val[:4]}••••{val[-4:]}"


# ==============================================================================
# VDM LEVERINGSADRESBOEK (DYNAMICS IMPORT + ALIASSEN + VASTE SLUITINGSDAGEN)
# ==============================================================================

def load_address_book():
    ensure_weekplan_dirs()
    if os.path.isfile(ADDRESS_BOOK_PATH):
        try:
            with open(ADDRESS_BOOK_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []


def save_address_book(entries):
    ensure_weekplan_dirs()
    entries_sorted = sorted(entries, key=lambda x: str(x.get("klantnaam") or x.get("leveringsnaam") or "").lower())
    with open(ADDRESS_BOOK_PATH, "w", encoding="utf-8") as f:
        json.dump(entries_sorted, f, ensure_ascii=False, indent=2)
    return entries_sorted


def format_address_line(entry):
    if not entry:
        return ""
    street = str(entry.get("street") or entry.get("address") or "").strip()
    zc = " ".join(p for p in (str(entry.get("zipcode") or "").strip(), str(entry.get("city") or "").strip()) if p).strip()
    parts = [p for p in (street, zc) if p]
    country = str(entry.get("country") or "BE").strip().upper()
    if parts and country not in ("", "BE", "BELGIUM", "BELGIË", "BELGIE"):
        parts.append(country)
    return ", ".join(parts)


def upsert_address_entry(entry_in):
    """Voegt een klant-leveringsadres toe of werkt het bij op basis van id / leveringsnaam / klantnr."""
    book = load_address_book()
    klantnaam = str(entry_in.get("klantnaam") or entry_in.get("leveringsnaam") or "").strip()
    leveringsnaam = str(entry_in.get("leveringsnaam") or klantnaam).strip()
    klantnr = str(entry_in.get("klantnr") or "").strip()
    aliases_raw = entry_in.get("aliases") or []
    if isinstance(aliases_raw, str):
        aliases_raw = [a.strip() for a in re.split(r"[,;|\n]+", aliases_raw) if a.strip()]
    aliases = list(dict.fromkeys([a.strip() for a in ([leveringsnaam] + list(aliases_raw)) if str(a or "").strip()]))

    blocked = sorted({int(d) for d in (entry_in.get("fixed_blocked_days") or []) if 1 <= int(d) <= 5})

    entry_id = str(entry_in.get("id") or "").strip()
    target = None
    nk_lev = _norm_key(leveringsnaam)
    nk_name = _norm_key(klantnaam)

    for item in book:
        if entry_id and item.get("id") == entry_id:
            target = item
            break
        if klantnr and item.get("klantnr") and item["klantnr"].strip().lower() == klantnr.lower():
            target = item
            break
        existing_keys = {_norm_key(item.get("leveringsnaam")), _norm_key(item.get("klantnaam"))} | {
            _norm_key(a) for a in (item.get("aliases") or [])
        }
        if nk_lev and nk_lev in existing_keys:
            target = item
            break
        if nk_name and nk_name in existing_keys:
            target = item
            break

    street = str(entry_in.get("street") or entry_in.get("address") or "").strip()
    zipcode = str(entry_in.get("zipcode") or "").strip()
    city = str(entry_in.get("city") or "").strip()
    country = str(entry_in.get("country") or "BE").strip().upper() or "BE"
    note = str(entry_in.get("note") or "").strip()

    # Invalidate cached lat/lng if address changed
    addr_changed = True
    if target:
        old_sig = (target.get("street"), target.get("zipcode"), target.get("city"), target.get("country"))
        new_sig = (street, zipcode, city, country)
        addr_changed = old_sig != new_sig

    lat = entry_in.get("lat")
    lng = entry_in.get("lng")
    if lat is None and target and not addr_changed:
        lat = target.get("lat")
        lng = target.get("lng")

    merged_aliases = aliases
    if target:
        merged_aliases = list(dict.fromkeys((target.get("aliases") or []) + aliases))

    record = {
        "id": (target.get("id") if target else None) or entry_id or f"ADDR_{_slug_id(klantnr or leveringsnaam or klantnaam)}",
        "klantnr": klantnr or (target.get("klantnr") if target else ""),
        "klantnaam": klantnaam or (target.get("klantnaam") if target else leveringsnaam),
        "leveringsnaam": leveringsnaam or (target.get("leveringsnaam") if target else klantnaam),
        "aliases": merged_aliases,
        "street": street,
        "zipcode": zipcode,
        "city": city,
        "country": country,
        "lat": float(lat) if lat not in (None, "") else None,
        "lng": float(lng) if lng not in (None, "") else None,
        "fixed_blocked_days": blocked,
        "note": note,
        "updated_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
    }

    if target is not None:
        idx = book.index(target)
        book[idx] = record
    else:
        book.append(record)

    save_address_book(book)
    return record


def delete_address_entry(entry_id):
    book = load_address_book()
    new_book = [b for b in book if b.get("id") != entry_id]
    save_address_book(new_book)
    return len(book) != len(new_book)


def match_address_for_leveringsnaam(leveringsnaam, book=None, klanten_cfg=None):
    """
    Zoekt deterministisch het leveringsadres voor een Dynamics Leveringsnaam.
    1) Exacte match op alias / leveringsnaam / klantnaam in leveringsadressen.json
    2) Token-match (bv. 'LENAERS' in 'LENAERS AFSLUITINGEN BV') als er exact 1 unieke kandidaat is
    """
    if book is None:
        book = load_address_book()
    nk = _norm_key(leveringsnaam)
    if not nk:
        return None

    # Pass 1: exact normalized match
    for entry in book:
        keys = {_norm_key(entry.get("leveringsnaam")), _norm_key(entry.get("klantnaam"))} | {
            _norm_key(a) for a in (entry.get("aliases") or [])
        }
        if nk in keys:
            return entry

    # Pass 2: unambiguous prefix / token match (min 4 chars)
    if len(nk) >= 4:
        cands = []
        for entry in book:
            hay = " ".join([
                _norm_key(entry.get("leveringsnaam")),
                _norm_key(entry.get("klantnaam")),
                " ".join(_norm_key(a) for a in (entry.get("aliases") or [])),
            ])
            tokens = set(hay.split())
            if nk in tokens or hay.startswith(nk + " "):
                cands.append(entry)
        if len(cands) == 1:
            return cands[0]

    return None


def _parse_blocked_days_text(raw):
    if not raw:
        return []
    if isinstance(raw, list):
        return sorted({int(d) for d in raw if str(d).isdigit() and 1 <= int(d) <= 5})
    s = str(raw).lower()
    days = set()
    mapping = [
        (1, ("ma", "mon", "1")),
        (2, ("di", "tue", "2")),
        (3, ("wo", "wed", "3")),
        (4, ("do", "thu", "4")),
        (5, ("vr", "fri", "5")),
    ]
    tokens = re.split(r"[,;/\s+|]+", s)
    for tok in tokens:
        if not tok:
            continue
        for d_num, pats in mapping:
            if tok == pats[2] or tok.startswith(pats[0]) or tok.startswith(pats[1]):
                days.add(d_num)
    return sorted(days)


def _read_generic_xlsx_rows(xlsx_bytes):
    """Pure-Python stdlib reader voor eender welke .xlsx tabel (Dynamics F&O compatibel)."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as z:
        names = set(z.namelist())
        shared = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{{{ns}}}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{ns}}}t")))

        sheet_path = None
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            rels = {}
            for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
                rels[rel.attrib.get("Id", "")] = rel.attrib.get("Target", "")
            wb_root = ET.fromstring(z.read("xl/workbook.xml"))
            for sh in wb_root.findall(f".//{{{ns}}}sheet"):
                rid = sh.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id", "")
                tgt = rels.get(rid, "").lstrip("/")
                if tgt and not tgt.startswith("xl/"):
                    tgt = "xl/" + tgt
                if tgt in names:
                    sheet_path = tgt
                    break
        if not sheet_path:
            for cand in sorted(names):
                if cand.startswith("xl/worksheets/sheet") and cand.endswith(".xml"):
                    sheet_path = cand
                    break
        if not sheet_path:
            return []

        ws_root = ET.fromstring(z.read(sheet_path))
        rows = []
        for row_el in ws_root.findall(f".//{{{ns}}}sheetData/{{{ns}}}row"):
            cells = {}
            seq = 0
            for c_el in row_el.findall(f"{{{ns}}}c"):
                ref = c_el.attrib.get("r", "")
                m = re.match(r"^([A-Za-z]+)", ref)
                col_idx = pakbon_engine._col_to_idx(m.group(1)) if m else seq
                seq = col_idx + 1
                ctype = c_el.attrib.get("t", "")
                val = ""
                if ctype == "s":
                    v_el = c_el.find(f"{{{ns}}}v")
                    if v_el is not None and v_el.text and v_el.text.isdigit():
                        idx_s = int(v_el.text)
                        val = shared[idx_s] if idx_s < len(shared) else ""
                elif ctype == "inlineStr":
                    val = "".join(t.text or "" for t in c_el.iter(f"{{{ns}}}t"))
                else:
                    v_el = c_el.find(f"{{{ns}}}v")
                    val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                cells[col_idx] = val.strip()
            if cells:
                max_c = max(cells.keys())
                row_list = [cells.get(i, "") for i in range(max_c + 1)]
                if any(row_list):
                    rows.append(row_list)
        return rows


def import_dynamics_addresses_bytes(filename, file_bytes):
    """
    Importeert een eenmalige Dynamics klanten-adreslijst (.xlsx of .csv) in leveringsadressen.json.
    Herkent zowel Nederlandse als Engelse Dynamics F&O kolomnamen.
    """
    ext = os.path.splitext(filename or "")[1].lower()
    if ext == ".xlsx":
        raw_rows = _read_generic_xlsx_rows(file_bytes)
    else:
        try:
            text = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = file_bytes.decode("latin-1", errors="replace")
        sample = text[:4096]
        delim = ";" if sample.count(";") >= sample.count(",") else ","
        if sample.count("\t") > max(sample.count(";"), sample.count(",")):
            delim = "\t"
        raw_rows = [
            [c.strip() for c in row]
            for row in csv.reader(io.StringIO(text), delimiter=delim)
            if any(c.strip() for c in row)
        ]

    if len(raw_rows) < 2:
        raise ValueError("Bestand bevat geen herkenbare koprij en klantrijen.")

    # Find header row (first row with at least 2 recognizable keywords)
    header_idx = 0
    for i, r in enumerate(raw_rows[:8]):
        joined = " ".join(c.lower() for c in r)
        hits = sum(1 for kw in ("klant", "naam", "name", "straat", "street", "adres", "postcode", "zip", "gemeente", "city") if kw in joined)
        if hits >= 2:
            header_idx = i
            break

    headers = [c.strip().lower() for c in raw_rows[header_idx]]

    def _find_col(*candidates, exclude=None):
        excl = set(exclude or [])
        # Pass 1: exact header match
        for cand in candidates:
            for idx, h in enumerate(headers):
                if idx in excl:
                    continue
                if h == cand:
                    return idx
        # Pass 2: substring match (only for descriptive keywords >= 4 chars)
        for cand in candidates:
            if len(cand) < 4:
                continue
            for idx, h in enumerate(headers):
                if idx in excl:
                    continue
                if cand in h:
                    return idx
        return None

    c_klantnr = _find_col("klantnr", "klantnummer", "accountnum", "customer account", "rekeningnummer", "debiteur")
    c_naam = _find_col("klantnaam", "customer name", "organisatienaam", "bedrijfsnaam", "naam", "name", exclude=[c_klantnr])
    c_lev = _find_col("leveringsnaam", "deliveryname", "delivery name", "zoeknaam", "searchname", "alias", exclude=[c_klantnr])
    c_straat = _find_col("leverstraat", "delivery street", "straatnaam", "straat", "street", "leveradres", "adres", "address", exclude=[c_klantnr])
    c_hnr = _find_col("huisnummer", "streetnumber", "huisnr", "nr", exclude=[c_klantnr, c_naam, c_lev, c_straat])
    c_zip = _find_col("postcode", "zipcode", "zip/postal code", "postal code", "zip", exclude=[c_klantnr])
    c_city = _find_col("gemeente", "delivery city", "plaats", "stad", "city", exclude=[c_klantnr])
    c_country = _find_col("land", "countryregionid", "country", "land/regio", exclude=[c_klantnr])
    c_blocked = _find_col("sluitingsdagen", "verboden dagen", "niet leveren", "blocked_days", "gesloten", exclude=[c_klantnr])
    c_note = _find_col("losnotitie", "notitie", "opmerking", "note", "leverinstructie", exclude=[c_klantnr])

    if c_naam is None and c_lev is None:
        raise ValueError("Geen kolom voor 'Klantnaam' of 'Leveringsnaam' gevonden in de koprij.")
    if c_straat is None and c_city is None:
        raise ValueError("Geen adreskolommen ('Straat'/'Adres' of 'Postcode'/'Gemeente') gevonden.")

    imported = 0
    skipped = 0

    def _cell(row, idx):
        if idx is None or idx >= len(row):
            return ""
        return str(row[idx] or "").strip()

    for row in raw_rows[header_idx + 1:]:
        naam = _cell(row, c_naam)
        lev = _cell(row, c_lev) or naam
        if not naam and not lev:
            skipped += 1
            continue
        straat = _cell(row, c_straat)
        hnr = _cell(row, c_hnr)
        if straat and hnr and hnr not in straat:
            straat = f"{straat} {hnr}".strip()
        zipcode = _cell(row, c_zip)
        city = _cell(row, c_city)
        # Clean Excel numeric postcode like '3980.0'
        if zipcode.endswith(".0") and zipcode[:-2].isdigit():
            zipcode = zipcode[:-2]
        if not straat and not city:
            skipped += 1
            continue

        upsert_address_entry({
            "klantnr": _cell(row, c_klantnr),
            "klantnaam": naam or lev,
            "leveringsnaam": lev,
            "street": straat,
            "zipcode": zipcode,
            "city": city,
            "country": _cell(row, c_country) or "BE",
            "fixed_blocked_days": _parse_blocked_days_text(_cell(row, c_blocked)),
            "note": _cell(row, c_note),
        })
        imported += 1

    return {"ok": True, "imported": imported, "skipped": skipped, "total_book": len(load_address_book())}


# ==============================================================================
# WEEKPLAN STATE & MULTI-FILE DYNAMICS BACKORDER SCANNER
# ==============================================================================

def _deep_merge_settings(saved_settings):
    out = json.loads(json.dumps(DEFAULT_SETTINGS))
    if not isinstance(saved_settings, dict):
        return out
    if saved_settings.get("api_url"):
        out["api_url"] = str(saved_settings["api_url"]).strip().rstrip("/")
    if isinstance(saved_settings.get("depot"), dict):
        out["depot"].update({k: v for k, v in saved_settings["depot"].items() if v is not None})
    if isinstance(saved_settings.get("params"), dict):
        out["params"].update({k: v for k, v in saved_settings["params"].items() if v is not None})
    return out


def load_weekplan_state():
    ensure_weekplan_dirs()
    state = None
    if os.path.isfile(WEEKPLAN_STATE_PATH):
        try:
            with open(WEEKPLAN_STATE_PATH, "r", encoding="utf-8") as f:
                state = json.load(f)
        except Exception:
            state = None
    if not isinstance(state, dict):
        state = {
            "scanned_at": "",
            "source_files": [],
            "settings": json.loads(json.dumps(DEFAULT_SETTINGS)),
            "items": [],
            "last_plan": None,
        }
    state["settings"] = _deep_merge_settings(state.get("settings"))
    state.setdefault("items", [])
    state.setdefault("source_files", [])
    return state


def save_weekplan_state(state):
    ensure_weekplan_dirs()
    with open(WEEKPLAN_STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)
    return state


def _summarize_customer_rows(rows):
    orders = sorted({str(r.get("verkooporder") or "").strip() for r in rows if str(r.get("verkooporder") or "").strip()})
    pos_qty = 0.0
    retour_count = 0
    poorten = 0
    palen = 0
    panelen = 0
    klaar_rows = 0

    for r in rows:
        q = float(r.get("aantal") or 0.0)
        if q < 0 or r.get("is_retour"):
            retour_count += 1
        else:
            pos_qty += q
        txt = str(r.get("tekst") or "").lower()
        q_abs = int(round(abs(q))) if q else 1
        if any(k in txt for k in ("poort", "ep ", "dp ", "epds", "dpds", "kader", "vleugel")):
            poorten += q_abs
        elif any(k in txt for k in ("paal", "palen", "rp ", "sp ", "vp", "pp ")):
            palen += q_abs
        elif any(k in txt for k in ("paneel", "panelen", "mat ", "matten", "ds 2d", "3d", "gaas")):
            panelen += q_abs

        prod = str(r.get("productie") or "").upper()
        if "KL" in prod or str(r.get("klaar_gezet") or "").strip():
            klaar_rows += 1

    return {
        "order_count": len(orders),
        "order_refs": orders,
        "row_count": len(rows),
        "total_qty": round(pos_qty, 1),
        "retour_count": retour_count,
        "poorten_count": poorten,
        "palen_count": palen,
        "panelen_count": panelen,
        "klaar_rows": klaar_rows,
    }


def refresh_items_with_address_book(state):
    """Synchroniseert alle openstaande weekplan-items met het actuele leveringsadresboek."""
    book = load_address_book()
    klanten_cfg = []
    try:
        klanten_cfg = load_config_json()
    except Exception:
        pass

    for item in state.get("items") or []:
        match = match_address_for_leveringsnaam(item.get("leveringsnaam"), book=book, klanten_cfg=klanten_cfg)
        if match:
            item["address_entry_id"] = match["id"]
            item["klantnr"] = match.get("klantnr") or ""
            item["klantnaam"] = match.get("klantnaam") or item.get("leveringsnaam")
            item["street"] = match.get("street") or ""
            item["zipcode"] = match.get("zipcode") or ""
            item["city"] = match.get("city") or ""
            item["country"] = match.get("country") or "BE"
            item["full_address"] = format_address_line(match)
            item["lat"] = match.get("lat")
            item["lng"] = match.get("lng")
            fixed_b = sorted({int(d) for d in (match.get("fixed_blocked_days") or []) if 1 <= int(d) <= 5})
            item["fixed_blocked_days"] = fixed_b
            if not item.get("blocked_days_edited"):
                item["blocked_days"] = list(fixed_b)
            if not item.get("note") and match.get("note"):
                item["note"] = match["note"]
            item["has_address"] = bool(item["full_address"])
        else:
            item["address_entry_id"] = ""
            item["full_address"] = format_address_line(item)
            item["has_address"] = bool(item["full_address"])
            item.setdefault("fixed_blocked_days", [])
    return state


def scan_weekplan_folder(state=None):
    """
    Leest alle .xlsx backorderbestanden uit confidential/weekplanning/,
    groepeert per unieke Leveringsnaam en behoudt bestaande gebruikerskeuzes (laadniveau, geblokkeerde dagen, status).
    """
    ensure_weekplan_dirs()
    if state is None:
        state = load_weekplan_state()

    prev_by_key = {_norm_key(it.get("leveringsnaam")): it for it in (state.get("items") or [])}

    xlsx_files = sorted(
        f for f in os.listdir(WEEKPLAN_DROP_DIR)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    )

    grouped_rows = {}
    grouped_display = {}
    grouped_files = {}
    seen_sigs = {}
    parse_errors = []

    for fname in xlsx_files:
        fpath = os.path.join(WEEKPLAN_DROP_DIR, fname)
        try:
            parsed = pakbon_engine.parse_fo_orderregels_xlsx(fpath)
        except Exception as exc:
            parse_errors.append({"file": fname, "error": str(exc)})
            continue

        for row in parsed.get("rows") or []:
            lev = str(row.get("leveringsnaam") or "").strip()
            if not lev:
                # Fallback to filename slug when Dynamics file omits Leveringsnaam
                lev = os.path.splitext(fname)[0]
            nk = _norm_key(lev)
            if nk not in grouped_rows:
                grouped_rows[nk] = []
                grouped_display[nk] = lev
                grouped_files[nk] = []
                seen_sigs[nk] = set()
            if fname not in grouped_files[nk]:
                grouped_files[nk].append(fname)

            sig = (
                str(row.get("verkooporder") or "").strip(),
                str(row.get("tekst") or "").strip(),
                str(row.get("kleur_raw") or "").strip(),
                str(row.get("aantal") or ""),
                str(row.get("klantverwijzing") or "").strip(),
            )
            if sig in seen_sigs[nk]:
                continue
            seen_sigs[nk].add(sig)
            grouped_rows[nk].append(row)

    new_items = []
    for nk in sorted(grouped_rows.keys(), key=lambda k: grouped_display[k].lower()):
        lev = grouped_display[nk]
        rows = grouped_rows[nk]
        summary = _summarize_customer_rows(rows)
        prev = prev_by_key.get(nk) or {}

        item = {
            "id": prev.get("id") or f"WP_{_slug_id(lev)}",
            "leveringsnaam": lev,
            "klantnaam": prev.get("klantnaam") or lev,
            "klantnr": prev.get("klantnr") or "",
            "source_files": grouped_files[nk],
            "load_units": max(1, min(6, int(prev.get("load_units") or 2))),  # default 2/6 (1/3) tot Nick aanpast
            "load_confirmed": bool(prev.get("load_confirmed", False)),
            "blocked_days": sorted({int(d) for d in (prev.get("blocked_days") or []) if 1 <= int(d) <= 5}),
            "blocked_days_edited": bool(prev.get("blocked_days_edited", False)),
            "fixed_blocked_days": prev.get("fixed_blocked_days") or [],
            "priority": prev.get("priority") if prev.get("priority") in ("must", "flexible", "skip") else "must",
            "locked_day": prev.get("locked_day"),
            "locked_trip": prev.get("locked_trip"),
            "note": prev.get("note") or "",
            "street": prev.get("street") or "",
            "zipcode": prev.get("zipcode") or "",
            "city": prev.get("city") or "",
            "country": prev.get("country") or "BE",
            "lat": prev.get("lat"),
            "lng": prev.get("lng"),
            "summary": summary,
            "rows": rows,
        }
        new_items.append(item)

    state["items"] = new_items
    state["source_files"] = xlsx_files
    state["parse_errors"] = parse_errors
    state["scanned_at"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

    refresh_items_with_address_book(state)
    save_weekplan_state(state)
    return state


def save_uploaded_backorders(files_list):
    """Slaat 1 of meerdere geüploade .xlsx-bestanden op in confidential/weekplanning/ en herscant."""
    ensure_weekplan_dirs()
    saved = []
    for fobj in files_list:
        raw_name = os.path.basename(str(fobj.get("filename") or "backorder.xlsx"))
        safe_name = re.sub(r"[^A-Za-z0-9._ -]+", "_", raw_name).strip() or "backorder.xlsx"
        if not safe_name.lower().endswith(".xlsx"):
            continue
        dst = os.path.join(WEEKPLAN_DROP_DIR, safe_name)
        with open(dst, "wb") as f:
            f.write(fobj["bytes"])
        saved.append(safe_name)
    state = scan_weekplan_folder()
    return {"ok": True, "saved_files": saved, "state": state}


def clear_weekplan_drop_folder():
    ensure_weekplan_dirs()
    removed = 0
    for f in os.listdir(WEEKPLAN_DROP_DIR):
        if f.lower().endswith(".xlsx") and not f.startswith("~$"):
            os.remove(os.path.join(WEEKPLAN_DROP_DIR, f))
            removed += 1
    state = load_weekplan_state()
    state["items"] = []
    state["source_files"] = []
    state["last_plan"] = None
    save_weekplan_state(state)
    return {"ok": True, "removed": removed, "state": state}


# ==============================================================================
# COMMUNICATIE MET ROUTE-OPTIMIZER (STRIKTE SSL + OPTIONELE X-API-KEY)
# ==============================================================================

def _http_json_request(url, method="GET", payload=None, timeout=30.0):
    headers = {
        "Accept": "application/json",
        "User-Agent": "VDM-Studio-Weekplanner/1.0",
    }
    api_key = load_api_key()
    if api_key:
        headers["X-API-Key"] = api_key

    data = None
    if payload is not None:
        headers["Content-Type"] = "application/json"
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")

    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    ssl_ctx = ssl.create_default_context()
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_ctx) as resp:
            body = resp.read().decode("utf-8")
            return json.loads(body) if body else {}
    except urllib.error.HTTPError as exc:
        err_body = ""
        try:
            err_body = exc.read().decode("utf-8", errors="replace")
            err_json = json.loads(err_body)
            detail = err_json.get("detail") or err_body
        except Exception:
            detail = err_body or str(exc)
        raise RuntimeError(f"route-optimizer HTTP {exc.code}: {detail}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(
            f"Kan geen verbinding maken met route-optimizer op {url} ({exc.reason}). "
            "Start route-optimizer of gebruik 'Exporteer JSON' voor offline uitwisseling."
        ) from exc


def check_optimizer_health(settings):
    api_url = str((settings or {}).get("api_url") or DEFAULT_SETTINGS["api_url"]).rstrip("/")
    try:
        res = _http_json_request(f"{api_url}/api/health", method="GET", timeout=2.0)
        return {"online": True, "api_url": api_url, "detail": res}
    except Exception as exc:
        return {"online": False, "api_url": api_url, "error": str(exc)}


def build_optimizer_payload(state):
    settings = _deep_merge_settings(state.get("settings"))
    stops_payload = []
    for item in state.get("items") or []:
        if item.get("priority") == "skip":
            continue
        stops_payload.append({
            "id": item["id"],
            "name": item.get("klantnaam") or item.get("leveringsnaam") or item["id"],
            "leveringsnaam": item.get("leveringsnaam") or "",
            "address": item.get("street") or "",
            "zipcode": item.get("zipcode") or "",
            "city": item.get("city") or "",
            "country": item.get("country") or "BE",
            "lat": item.get("lat"),
            "lng": item.get("lng"),
            "load_units": max(1, min(6, int(item.get("load_units") or 1))),
            "blocked_days": sorted({int(d) for d in (item.get("blocked_days") or []) if 1 <= int(d) <= 5}),
            "priority": item.get("priority") or "must",
            "locked_day": item.get("locked_day"),
            "locked_trip": item.get("locked_trip"),
            "note": item.get("note") or "",
            "order_count": int((item.get("summary") or {}).get("order_count") or 0),
            "order_refs": (item.get("summary") or {}).get("order_refs") or [],
        })
    return {
        "depot": settings["depot"],
        "stops": stops_payload,
        "params": settings["params"],
    }


def _cache_geocoded_coords_back(state, plan_result):
    """Bewaar geocodeerde coördinaten uit route-optimizer terug in adresboek & state voor snellere volgende runs."""
    coords_by_id = {}
    for d in plan_result.get("days") or []:
        for tr in d.get("trips") or []:
            for st in tr.get("stops") or []:
                if st.get("lat") is not None and st.get("lng") is not None:
                    coords_by_id[st["id"]] = (st["lat"], st["lng"])

    if not coords_by_id:
        return

    book = load_address_book()
    book_by_id = {b["id"]: b for b in book}
    book_changed = False

    for item in state.get("items") or []:
        if item["id"] in coords_by_id:
            lat, lng = coords_by_id[item["id"]]
            item["lat"] = lat
            item["lng"] = lng
            eid = item.get("address_entry_id")
            if eid and eid in book_by_id:
                if book_by_id[eid].get("lat") != lat or book_by_id[eid].get("lng") != lng:
                    book_by_id[eid]["lat"] = lat
                    book_by_id[eid]["lng"] = lng
                    book_changed = True
    if book_changed:
        save_address_book(book)

    depot_res = plan_result.get("depot") or {}
    if depot_res.get("lat") is not None and depot_res.get("lng") is not None:
        state["settings"]["depot"]["lat"] = depot_res["lat"]
        state["settings"]["depot"]["lng"] = depot_res["lng"]


def run_weekplan_optimize(state):
    payload = build_optimizer_payload(state)
    api_url = str(state["settings"].get("api_url") or DEFAULT_SETTINGS["api_url"]).rstrip("/")
    res = _http_json_request(f"{api_url}/api/weekplan/optimize", method="POST", payload=payload, timeout=45.0)
    res["generated_at"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    state["last_plan"] = res
    _cache_geocoded_coords_back(state, res)
    save_weekplan_state(state)
    return res


def run_weekplan_recalculate(state, assignments, auto_order_stops=True):
    payload = build_optimizer_payload(state)
    payload["assignments"] = assignments
    payload["auto_order_stops"] = bool(auto_order_stops)
    api_url = str(state["settings"].get("api_url") or DEFAULT_SETTINGS["api_url"]).rstrip("/")
    res = _http_json_request(f"{api_url}/api/weekplan/recalculate", method="POST", payload=payload, timeout=30.0)
    res["generated_at"] = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    state["last_plan"] = res
    _cache_geocoded_coords_back(state, res)
    save_weekplan_state(state)
    return res


def export_weekplan_exchange_json(state):
    """Exporteert volledige week-input + huidig plan als 1 draagbaar JSON-bestand naar 05_Weekplanning/."""
    ensure_weekplan_dirs()
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    fname = f"VDM_Weekplanning_Export_{stamp}.json"
    out_path = os.path.join(WEEKPLAN_OUT_DIR, fname)
    bundle = {
        "schema": "vdm_weekplan_exchange_v1",
        "exported_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "request": build_optimizer_payload(state),
        "last_plan": state.get("last_plan"),
    }
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(bundle, f, ensure_ascii=False, indent=2)
    return {"ok": True, "filename": fname, "path": out_path}


def import_weekplan_result_json(state, raw_bytes):
    data = json.loads(raw_bytes.decode("utf-8"))
    plan = data.get("last_plan") if isinstance(data, dict) and "last_plan" in data and data["last_plan"] else data
    if not isinstance(plan, dict) or "days" not in plan:
        raise ValueError("Ongeldig weekplanning-resultaat JSON (veld 'days' ontbreekt).")
    plan["generated_at"] = plan.get("generated_at") or datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    state["last_plan"] = plan
    _cache_geocoded_coords_back(state, plan)
    save_weekplan_state(state)
    return plan


# ==============================================================================
# KOPPELING NAAR PAKBON / PICKLIJST-TAB
# ==============================================================================

def send_customer_to_pakbon(state, item_id):
    """Laadt de orderregels van 1 klant uit Weekplanning rechtstreeks in de Pakbon/Picklijst-tab."""
    target = next((it for it in (state.get("items") or []) if it["id"] == item_id), None)
    if not target:
        raise ValueError("Klant niet gevonden in huidige weekplanning.")
    rows = target.get("rows") or []
    pk_state = {
        "source_filename": ", ".join(target.get("source_files") or ["Weekplanning"]),
        "loaded_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "klant_label": target.get("klantnaam") or target.get("leveringsnaam") or "Klant",
        "klanten": [target.get("leveringsnaam") or target.get("klantnaam") or "Klant"],
        "headers": [
            "Leveringsnaam", "Kleur", "Tekst", "Aantal", "Klaar gezet",
            "Geladen", "Productie", "Verkooporder", "Klantverwijzing", "Bestelopdracht van klant",
        ],
        "rows": rows,
    }
    pakbon_engine.save_pakbon_state(pk_state)
    return {"ok": True, "klant_label": pk_state["klant_label"], "row_count": len(rows)}


# ==============================================================================
# PURE-PYTHON VECTOR PDF GENERATOR (WEEKOVERZICHT + CHAUFFEURSRITBLADEN)
# ==============================================================================

def _fmt_dur(minutes):
    m = int(round(max(0.0, float(minutes or 0))))
    h, mm = divmod(m, 60)
    return f"{mm}m" if h == 0 else f"{h}u {mm:02d}m"


def _draw_load_bar_pdf(pdf, x, y_top, w, h, load_units, cap=6, fill_hex="1B5E20"):
    seg_gap = 2.0
    seg_w = (w - seg_gap * (cap - 1)) / max(1, cap)
    for i in range(cap):
        sx = x + i * (seg_w + seg_gap)
        is_filled = i < load_units
        col = "DC2626" if (is_filled and load_units > cap) else (fill_hex if is_filled else "E2E8F0")
        pdf.rect(sx, y_top, seg_w, h, fill_hex=col, stroke_hex="CBD5E1", line_w=0.4)


def generate_weekplan_pdf(state, out_path=None):
    """
    Genereert een professionele A4 Landscape PDF met:
      - Pagina 1: Ma–Vr Weekoverzicht (KPI's, alle dagritten, laadgraad, herladen, EU-conformiteit)
      - Vervolgpagina's: 1 Chauffeurs-Ritblad per actieve rit (volgorde, ETA, lostijd, EU-pauze, adres, orders, Maps-link)
    """
    plan = state.get("last_plan")
    if not plan or not plan.get("days"):
        raise ValueError("Er is nog geen berekende weekplanning om naar PDF te exporteren.")

    ensure_weekplan_dirs()
    if out_path is None:
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        out_path = os.path.join(WEEKPLAN_OUT_DIR, f"VDM_Weekplanning_{stamp}.pdf")

    pdf = pakbon_engine._PdfCanvas()
    M = 28.0
    usable_w = pdf.PAGE_W - 2 * M
    summary = plan.get("summary") or {}
    depot = plan.get("depot") or state["settings"]["depot"]
    cap = int((plan.get("params") or {}).get("truck_capacity") or 6)
    gen_at = plan.get("generated_at") or datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

    # ── PAGINA 1: WEEKOVERZICHT ──────────────────────────────────────────────
    pdf.new_page()
    pdf.rect(M, 24, usable_w, 46, fill_hex="1B5E20")
    pdf.text(M + 14, 44, "VANDERMAESEN NV  |  WEEKPLANNING VRACHTWAGEN (Ma - Vr)", size=13, bold=True, color_hex="FFFFFF")
    depot_str = depot.get("full_address") or format_address_line(depot) or depot.get("address", "")
    pdf.text(M + 14, 60, f"Depot: {depot_str}   |   Gegenereerd: {gen_at}", size=8.5, color_hex="DCFCE7")

    eu_ok = bool(summary.get("eu_compliant", True))
    eu_bg = "DCFCE7" if eu_ok else "FEE2E2"
    eu_fg = "166534" if eu_ok else "991B1B"
    eu_txt = "EU 561/2006 CONFORM" if eu_ok else f"LET OP: {summary.get('eu_error_count', 1)} EU/CAP WAARSCHUWING(EN)"
    pdf.rect(M + usable_w - 210, 34, 198, 24, fill_hex=eu_bg)
    pdf.text(M + usable_w - 210, 49, eu_txt, size=8.5, bold=True, color_hex=eu_fg, align="center", box_w=198)

    # KPI strook
    y = 82.0
    kpis = [
        ("Rijdagen / Ritten", f"{summary.get('days_used', 0)} dagen  ({summary.get('total_trips', 0)} ritten, {summary.get('reload_trips', 0)} herladen)"),
        ("Klanten & Vracht", f"{summary.get('planned_stops', 0)} klanten  |  {summary.get('total_load_units', 0)}/{summary.get('total_trips', 0)*cap} vakjes ({summary.get('avg_trip_fill_pct', 0)}%)"),
        ("Totale Afstand", f"{summary.get('total_km', 0)} km"),
        ("Rijtijd / Diensttijd", f"{summary.get('total_drive_label', '0m')} rijden  |  {summary.get('total_spread_label', '0m')} dienst"),
    ]
    kw = (usable_w - 24) / 4.0
    for idx, (lbl, val) in enumerate(kpis):
        kx = M + idx * (kw + 8)
        pdf.rect(kx, y, kw, 42, fill_hex="F8FAFC", stroke_hex="CBD5E1", line_w=0.6)
        pdf.text(kx + 8, y + 15, lbl, size=7.5, bold=True, color_hex="64748B")
        pdf.text(kx + 8, y + 31, val, size=9, bold=True, color_hex="0F172A")

    # Week-tabel header
    y = 138.0
    cols = [
        ("Dag / Rit", 92),
        ("Vertrek - Terug", 86),
        ("Laadgraad", 92),
        ("KM / Rijtijd", 86),
        ("Pauze / Herl.", 74),
        ("Klanten (in optimale ritvolgorde)", usable_w - 430),
    ]
    pdf.rect(M, y, usable_w, 22, fill_hex="1E293B")
    cx = M
    for title, cw in cols:
        pdf.text(cx + 6, y + 14, title, size=8, bold=True, color_hex="FFFFFF")
        cx += cw
    y += 22.0

    for day in plan.get("days") or []:
        d_num = int(day.get("day") or 1)
        d_col = DAY_COLORS_HEX.get(d_num, "1B5E20")
        trips = day.get("trips") or []
        if not trips:
            rh = 24.0
            pdf.rect(M, y, usable_w, rh, fill_hex="F8FAFC", stroke_hex="E2E8F0", line_w=0.4)
            pdf.rect(M, y, 4, rh, fill_hex="CBD5E1")
            pdf.text(M + 10, y + 15, f"{day.get('day_name', '')}", size=8.5, bold=True, color_hex="94A3B8")
            pdf.text(M + 100, y + 15, "Geen ritten gepland (vrije dag / reserve)", size=8, color_hex="94A3B8")
            y += rh
            continue

        for tr in trips:
            stops = tr.get("stops") or []
            klant_str = "  ->  ".join(f"{s['seq']}. {s['name']} ({s['load_units']}/{cap})" for s in stops)
            wrapped = pakbon_engine._pdf_wrap_text(klant_str, cols[5][1] - 12, 8.0, False)
            rh = max(32.0, 12.0 + len(wrapped) * 11.5)
            bg = "FFFFFF" if tr["trip_nr"] == 1 else "FFFBEB"
            pdf.rect(M, y, usable_w, rh, fill_hex=bg, stroke_hex="CBD5E1", line_w=0.5)
            pdf.rect(M, y, 4, rh, fill_hex=d_col)

            cx = M
            lbl = f"{day.get('day_name', '')}"
            sub = f"Rit {tr['trip_nr']}" + (" (Herladen)" if tr.get("is_reload") else "")
            pdf.text(cx + 8, y + 13, lbl, size=8.5, bold=True, color_hex=d_col)
            pdf.text(cx + 8, y + 24, sub, size=7.5, color_hex="475569")
            cx += cols[0][1]

            pdf.text(cx + 6, y + 15, f"{tr.get('depart_hhmm', '')} - {tr.get('return_hhmm', '')}", size=8.5, bold=True)
            cx += cols[1][1]

            _draw_load_bar_pdf(pdf, cx + 6, y + 6, 62, 9, int(tr.get("load_units") or 0), cap=cap, fill_hex=d_col)
            pdf.text(cx + 6, y + 26, f"{tr.get('load_units', 0)}/{cap} vakjes", size=7.5, bold=True, color_hex="334155")
            cx += cols[2][1]

            pdf.text(cx + 6, y + 13, f"{tr.get('total_km', 0)} km", size=8.5, bold=True)
            pdf.text(cx + 6, y + 24, f"{_fmt_dur(tr.get('drive_min', 0))} rijden", size=7.5, color_hex="475569")
            cx += cols[3][1]

            info_p = []
            if tr.get("break_min"):
                info_p.append(f"EU {_fmt_dur(tr['break_min'])}")
            if tr.get("is_reload"):
                info_p.append(f"Herl. {tr.get('reload_minutes', 45)}m")
            pdf.text(cx + 6, y + 16, " / ".join(info_p) or "-", size=7.5, color_hex="475569")
            cx += cols[4][1]

            for li, line_txt in enumerate(wrapped):
                pdf.text(cx + 6, y + 13 + li * 11.5, line_txt, size=8.0, color_hex="0F172A")

            y += rh

    # Niet ingepland (indien aanwezig)
    unassigned = plan.get("unassigned") or []
    if unassigned and y < pdf.PAGE_H - 70:
        y += 10
        pdf.rect(M, y, usable_w, 18, fill_hex="FEF2F2", stroke_hex="FCA5A5", line_w=0.6)
        pdf.text(M + 8, y + 12, f"NIET INGEPLAND ({len(unassigned)}): " + ", ".join(f"{u['name']} ({u.get('load_units', '?')}/{cap})" for u in unassigned[:6]), size=8, bold=True, color_hex="991B1B")

    pdf.text(M, pdf.PAGE_H - 16, "VDM Prijslijst & Ritplanner Studio  |  Overzichtspagina (Pagina 1)", size=7.5, color_hex="64748B")

    # ── VERVOLGPAGINA'S: 1 CHAUFFEURS-RITBLAD PER RIT ────────────────────────
    page_nr = 1
    for day in plan.get("days") or []:
        d_num = int(day.get("day") or 1)
        d_col = DAY_COLORS_HEX.get(d_num, "1B5E20")
        for tr in day.get("trips") or []:
            page_nr += 1
            pdf.new_page()
            trip_title = f"CHAUFFEURS-RITBLAD  |  {day.get('day_name', '').upper()} - RIT {tr['trip_nr']}"
            if tr.get("is_reload"):
                trip_title += f" (HERLADEN VANAF {tr.get('reload_start_hhmm', '')})"
            pdf.rect(M, 24, usable_w, 42, fill_hex=d_col)
            pdf.text(M + 14, 43, trip_title, size=12.5, bold=True, color_hex="FFFFFF")
            pdf.text(
                M + 14, 57,
                f"Vertrek depot: {tr.get('depart_hhmm', '')}   |   Terug depot: {tr.get('return_hhmm', '')}   |   "
                f"Afstand: {tr.get('total_km', 0)} km   |   Rijtijd: {_fmt_dur(tr.get('drive_min', 0))}   |   "
                f"Lostijd: {_fmt_dur(tr.get('unload_min', 0))}",
                size=8.5, color_hex="F1F5F9",
            )
            # Laadgraad-blokjes rechtsboven
            _draw_load_bar_pdf(pdf, M + usable_w - 130, 33, 114, 12, int(tr.get("load_units") or 0), cap=cap, fill_hex="FFFFFF")
            pdf.text(M + usable_w - 130, 58, f"Lading: {tr.get('load_units', 0)} / {cap} vakjes", size=8, bold=True, color_hex="FFFFFF", align="center", box_w=114)

            y = 78.0
            # Vertrekregel
            pdf.rect(M, y, usable_w, 22, fill_hex="F1F5F9", stroke_hex="CBD5E1", line_w=0.5)
            pdf.text(M + 8, y + 14, f"VERTREK  {tr.get('depart_hhmm', '')}  -  Depot Vandermaesen NV ({depot_str})", size=8.5, bold=True, color_hex="0F172A")
            y += 26.0

            # Tabel stops
            scols = [
                ("#", 24),
                ("Aankomst / Vertrek", 96),
                ("Klant & Leveringsadres", 250),
                ("Lading", 62),
                ("Lostijd", 50),
                ("Orders & Losnotitie", usable_w - 482),
            ]
            pdf.rect(M, y, usable_w, 20, fill_hex="1E293B")
            cx = M
            for t_lbl, cw in scols:
                pdf.text(cx + 5, y + 13, t_lbl, size=8, bold=True, color_hex="FFFFFF")
                cx += cw
            y += 20.0

            breaks_by_seq = {b.get("before_stop_seq"): b for b in (tr.get("breaks") or [])}

            for st in tr.get("stops") or []:
                # Verplichte EU-pauze vóór deze stop?
                brk = breaks_by_seq.get(st["seq"])
                if brk:
                    pdf.rect(M, y, usable_w, 20, fill_hex="FEF3C7", stroke_hex="F59E0B", line_w=0.6)
                    pdf.text(
                        M + 8, y + 13,
                        f"PAUZE {brk['start_hhmm']} - {brk['end_hhmm']} ({brk['duration_min']} min)  -  {brk['reason']}",
                        size=8, bold=True, color_hex="92400E",
                    )
                    y += 20.0

                addr_lines = pakbon_engine._pdf_wrap_text(st.get("address") or "-", scols[2][1] - 10, 7.8, False)
                refs = ", ".join((st.get("order_refs") or [])[:5])
                note_full = " | ".join(p for p in (refs, st.get("note") or "") if p) or "-"
                note_lines = pakbon_engine._pdf_wrap_text(note_full, scols[5][1] - 10, 7.8, False)
                rh = max(32.0, 16.0 + max(len(addr_lines), len(note_lines)) * 10.5)

                pdf.rect(M, y, usable_w, rh, fill_hex="FFFFFF", stroke_hex="CBD5E1", line_w=0.5)
                cx = M
                pdf.text(cx + 5, y + 15, str(st["seq"]), size=9.5, bold=True, color_hex=d_col)
                cx += scols[0][1]

                pdf.text(cx + 5, y + 13, f"{st.get('arrival_hhmm', '')} - {st.get('departure_hhmm', '')}", size=8.5, bold=True)
                pdf.text(cx + 5, y + 24, f"+{st.get('leg_km', 0)} km ({int(round(st.get('leg_min', 0)))}m)", size=7.2, color_hex="64748B")
                cx += scols[1][1]

                pdf.text(cx + 5, y + 13, str(st.get("name") or ""), size=8.5, bold=True, color_hex="0F172A")
                for li, al in enumerate(addr_lines):
                    pdf.text(cx + 5, y + 24 + li * 10.2, al, size=7.8, color_hex="334155")
                cx += scols[2][1]

                pdf.text(cx + 5, y + 16, f"{st.get('load_units', 1)}/{cap}", size=9, bold=True, color_hex=d_col)
                cx += scols[3][1]

                pdf.text(cx + 5, y + 16, f"{st.get('unload_min', 0)}m", size=8.2, color_hex="334155")
                cx += scols[4][1]

                for li, nl in enumerate(note_lines):
                    pdf.text(cx + 5, y + 13 + li * 10.2, nl, size=7.8, color_hex="334155")

                y += rh

            # Verplichte pauze vóór terugkeer depot?
            ret_brk = breaks_by_seq.get(None)
            if ret_brk:
                pdf.rect(M, y, usable_w, 20, fill_hex="FEF3C7", stroke_hex="F59E0B", line_w=0.6)
                pdf.text(
                    M + 8, y + 13,
                    f"PAUZE {ret_brk['start_hhmm']} - {ret_brk['end_hhmm']} ({ret_brk['duration_min']} min)  -  {ret_brk['reason']}",
                    size=8, bold=True, color_hex="92400E",
                )
                y += 20.0

            # Terugkeer depot
            y += 4
            pdf.rect(M, y, usable_w, 22, fill_hex="F1F5F9", stroke_hex="CBD5E1", line_w=0.5)
            pdf.text(
                M + 8, y + 14,
                f"TERUG OP DEPOT  {tr.get('return_hhmm', '')}  -  +{tr.get('return_leg_km', 0)} km ({int(round(tr.get('return_leg_min', 0)))}m)  |  Totaal rit: {tr.get('total_km', 0)} km",
                size=8.5, bold=True, color_hex="0F172A",
            )
            y += 30

            # Google Maps etappelink(s)
            maps_urls = tr.get("maps_urls") or []
            if maps_urls and y < pdf.PAGE_H - 45:
                pdf.text(M, y + 10, "Google Maps Navigatie-link (open digitaal of kopieer naar smartphone):", size=8, bold=True, color_hex="0284C7")
                y += 14
                for mi, url in enumerate(maps_urls[:2], start=1):
                    for ul in pakbon_engine._pdf_wrap_text(f"Etappe {mi}: {url}", usable_w, 7.0, False)[:3]:
                        pdf.text(M, y + 9, ul, size=7.0, color_hex="475569")
                        y += 10

            pdf.text(M, pdf.PAGE_H - 16, f"VDM Prijslijst & Ritplanner Studio  |  {day.get('day_name', '')} Rit {tr['trip_nr']} (Pagina {page_nr})", size=7.5, color_hex="64748B")

    pdf.write_pdf(out_path)
    return {"ok": True, "filename": os.path.basename(out_path), "path": out_path, "pages": len(pdf.pages)}
