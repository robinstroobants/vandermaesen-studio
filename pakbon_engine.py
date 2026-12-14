#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VDM Prijslijst Studio — Magazijn Pakbon & Picklijst Engine (Dynamics 365 F&O)
100% pure Python stdlib (geen externe pip-pakketten nodig op Mac & Windows HP EliteBook).

Verwerkt openstaande orderregels uit Dynamics 365 F&O naar:
  1. Picker-lijst      : enkel positieve, gelakte orders (met echte RAL-kleur + contrast + witregel per kleurwissel)
  2. Chauffeurs-lijst  : gelakte leverorders + negatieve retours (paars gemarkeerd om op te halen bij klant)
  3. Overzicht Nick    : alle regels (geel = gelakt/pick, rood = niet gelakt, paars = retour) + productie-info

Exporteert zowel:
  - 100% Excel-valide .xlsx met 3 printklare tabbladen (Picker, Chauffeur, Overzicht Nick)
  - Printklare A4 Landscape vector-PDF met alle 3 overzichten (elk vanaf een nieuwe pagina)
"""

import os
import re
import json
import math
import zlib
import zipfile
import datetime
import xml.etree.ElementTree as ET

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIDENTIAL_DIR = os.path.join(BASE_DIR, "confidential")
PAKBON_UPLOAD_DIR = os.path.join(CONFIDENTIAL_DIR, "pickinglists")
PAKBON_STATE_PATH = os.path.join(CONFIDENTIAL_DIR, "data", "pakbon_state.json")
PAKBON_OUT_DIR = os.path.join(CONFIDENTIAL_DIR, "output", "04_Pakbonnen_Picklijsten")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# ==============================================================================
# VOLLEDIGE RAL CLASSIC KLEURENTABEL + VDM PRINT-OPTIMALISATIE
# ==============================================================================
# Officiële RAL Classic sRGB hex-waarden (zonder '#').
# Voor VDM's kernkleur RAL 6005 (mosgroen) is een rijke, ook op kantoorprinters
# direct als groen herkenbare tint (#166534) gekozen i.p.v. bijna-zwart #114232.
RAL_CLASSIC_HEX = {
    # 1xxx Geel / Beige
    "1000": "BEBD7F", "1001": "C2B078", "1002": "C6A664", "1003": "E5BE01",
    "1004": "CDA434", "1005": "A98307", "1006": "E4A010", "1007": "DC9D00",
    "1011": "8A6642", "1012": "C7B446", "1013": "EAE6CA", "1014": "E1CC4F",
    "1015": "E6D690", "1016": "EDFF21", "1017": "F5D033", "1018": "F8F32B",
    "1019": "9E9764", "1020": "999950", "1021": "F3DA0B", "1023": "FAD201",
    "1024": "AEA04B", "1026": "FFFF00", "1027": "9D9101", "1028": "F4A900",
    "1032": "D6AE01", "1033": "F3A505", "1034": "EFA94A", "1035": "6A5D4D",
    "1036": "705335", "1037": "F39F18",
    # 2xxx Oranje
    "2000": "ED760E", "2001": "C93C20", "2002": "CB2821", "2003": "FF7514",
    "2004": "F44611", "2005": "FF2301", "2007": "FFA420", "2008": "F75E25",
    "2009": "F54021", "2010": "D84B20", "2011": "EC7C26", "2012": "E55137",
    "2013": "C35831",
    # 3xxx Rood
    "3000": "AF2B1E", "3001": "A52019", "3002": "A2231D", "3003": "9B111E",
    "3004": "75151E", "3005": "5E2129", "3007": "412227", "3009": "642424",
    "3011": "781F19", "3012": "C1876B", "3013": "A12312", "3014": "D36E70",
    "3015": "EA899A", "3016": "B32821", "3017": "E63244", "3018": "D53032",
    "3020": "CC0605", "3022": "D95030", "3024": "F80000", "3026": "FE0000",
    "3027": "C51D34", "3028": "CB3234", "3031": "B32428", "3032": "721422",
    "3033": "B44C43",
    # 4xxx Violet
    "4001": "6D3F5B", "4002": "922B3E", "4003": "DE4C8A", "4004": "641C34",
    "4005": "6C4675", "4006": "A03472", "4007": "4A192C", "4008": "924E7D",
    "4009": "A18594", "4010": "CF3476", "4011": "8673A1", "4012": "6C6874",
    # 5xxx Blauw
    "5000": "354D73", "5001": "1F3438", "5002": "20214F", "5003": "1D1E33",
    "5004": "18171C", "5005": "1E2460", "5007": "3E5F8A", "5008": "26252D",
    "5009": "025669", "5010": "0E294B", "5011": "231A24", "5012": "3B83BD",
    "5013": "1E213D", "5014": "606E8C", "5015": "2271B3", "5017": "063971",
    "5018": "3F888F", "5019": "1B5583", "5020": "1D334A", "5021": "256D7B",
    "5022": "252850", "5023": "49678D", "5024": "5D9B9B", "5025": "2A6478",
    "5026": "102C54",
    # 6xxx Groen
    "6000": "316650", "6001": "287233", "6002": "2D572C", "6003": "424632",
    "6004": "1F3A3D", "6005": "166534", "6006": "3E3B32", "6007": "2C3222",
    "6008": "36342A", "6009": "273A2D", "6010": "4D6F39", "6011": "6C7C59",
    "6012": "303D3A", "6013": "7C765A", "6014": "474135", "6015": "3D3D36",
    "6016": "1D6949", "6017": "587F40", "6018": "57A639", "6019": "B9CEAC",
    "6020": "37422F", "6021": "8A9977", "6022": "3A3327", "6024": "008351",
    "6025": "5E7A3C", "6026": "015D52", "6027": "84C3BE", "6028": "2C5545",
    "6029": "20603D", "6032": "317F43", "6033": "497E76", "6034": "7FB5B5",
    "6035": "1C542D", "6036": "193737", "6037": "008F39", "6038": "00BB2D",
    # 7xxx Grijs
    "7000": "78858B", "7001": "8A9597", "7002": "7E7B52", "7003": "6C7059",
    "7004": "969992", "7005": "646B63", "7006": "6D6552", "7008": "6A5F31",
    "7009": "4D5645", "7010": "4C514A", "7011": "434B4D", "7012": "4E5754",
    "7013": "464531", "7015": "434750", "7016": "383E42", "7021": "23282B",
    "7022": "332F2C", "7023": "686C5E", "7024": "474A51", "7026": "2F353B",
    "7030": "8B8C7A", "7031": "474B4E", "7032": "B8B799", "7033": "7D8471",
    "7034": "8F8B66", "7035": "CBD0CC", "7036": "7F7679", "7037": "7D7F7D",
    "7038": "B5B8B1", "7039": "6C6960", "7040": "9DA1AA", "7042": "8D948D",
    "7043": "4E5452", "7044": "CAC4B0", "7045": "909090", "7046": "82898F",
    "7047": "D0D0D0", "7048": "898176",
    # 8xxx Bruin
    "8000": "826C34", "8001": "955F20", "8002": "6C3B2A", "8003": "734222",
    "8004": "8E402A", "8007": "59351F", "8008": "6F4F28", "8011": "5B3A29",
    "8012": "592321", "8014": "382C1E", "8015": "633A34", "8016": "4C2F27",
    "8017": "45322E", "8019": "403A3A", "8022": "212121", "8023": "A65E2E",
    "8024": "79553D", "8025": "755C48", "8028": "4E3B31", "8029": "763C28",
    # 9xxx Wit / Zwart / Metaal
    "9001": "F4F0E2", "9002": "D7D7D7", "9003": "F4F4F4", "9004": "282828",
    "9005": "141414", "9006": "A5A5A5", "9007": "8F8F8F", "9010": "F5F3EC",
    "9011": "1C1C1C", "9016": "F6F6F6", "9017": "1E1E1E", "9018": "D7D7D7",
    "9022": "9C9C9C", "9023": "828282",
}

NON_RAL_FALLBACK = {
    "ZWART": "141414",
    "GROEN": "166534",
    "ANTRACIET": "383E42",
    "GRIJS": "64748B",
    "WIT": "F5F3EC",
    "ROOD": "B91C1C",
    "BLAUW": "1D4ED8",
    "BRUIN": "5B3A29",
    "GALVA": "CBD5E1",
    "VERZINKT": "CBD5E1",
    "SENDZIMIR": "CBD5E1",
    "RUW": "D6D3D1",
    "INOX": "E2E8F0",
    "ALU": "E2E8F0",
    "ONBEHANDELD": "D6D3D1",
}


def contrast_text_hex(bg_hex):
    """WCAG relatieve luminantie: geeft 'FFFFFF' voor donkere en '111827' voor lichte kleuren."""
    h = (bg_hex or "FFFFFF").lstrip("#").upper()
    if len(h) != 6:
        return "111827"
    r = int(h[0:2], 16) / 255.0
    g = int(h[2:4], 16) / 255.0
    b = int(h[4:6], 16) / 255.0

    def lin(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    lum = 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)
    return "FFFFFF" if lum < 0.36 else "111827"


def resolve_ral_style(kleur_raw):
    """
    Vertaalt een kleur-cel (bv. 'RAL 9005B', 'RAL 6005', 'RAL 9010', 'GALVA')
    naar dict met bg_hex, text_hex, border_hex, ral_code en kleur_key.
    """
    txt = str(kleur_raw or "").strip()
    key = re.sub(r"\s+", " ", txt).upper()
    if not txt:
        return {
            "label": "",
            "kleur_key": "",
            "ral_code": "",
            "bg_hex": "F8FAFC",
            "text_hex": "334155",
            "is_light": True,
        }

    m = re.search(r"(?:RAL\s*)?(\d{4})", key)
    if m and m.group(1) in RAL_CLASSIC_HEX:
        code = m.group(1)
        bg = RAL_CLASSIC_HEX[code]
        fg = contrast_text_hex(bg)
        return {
            "label": txt,
            "kleur_key": key,
            "ral_code": f"RAL {code}",
            "bg_hex": bg,
            "text_hex": fg,
            "is_light": (fg == "111827"),
        }

    for word, bg in NON_RAL_FALLBACK.items():
        if word in key:
            fg = contrast_text_hex(bg)
            return {
                "label": txt,
                "kleur_key": key,
                "ral_code": "",
                "bg_hex": bg,
                "text_hex": fg,
                "is_light": (fg == "111827"),
            }

    return {
        "label": txt,
        "kleur_key": key,
        "ral_code": "",
        "bg_hex": "E2E8F0",
        "text_hex": "111827",
        "is_light": True,
    }


# ==============================================================================
# DYNAMICS 365 F&O EXCEL PARSER (100% STDLIB, ONDERSTEUNT F&O QUIRKS)
# ==============================================================================
def _col_to_idx(col_str):
    idx = 0
    for ch in col_str.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def _idx_to_col(n):
    out = []
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def _natural_sort_key(text):
    parts = re.split(r"(\d+)", str(text or "").strip().upper())
    return [int(p) if p.isdigit() else p for p in parts]


def _parse_number(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "")
    if not s:
        return 0.0
    # Europees formaat bv. "1.250,50" vs US "-2.00"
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
        return 0.0


def format_qty(val):
    """Formatteert aantallen netjes: 30.0 -> '30', -2.0 -> '-2', 1.5 -> '1,5'."""
    f = float(val)
    if abs(f - round(f)) < 1e-6:
        return str(int(round(f)))
    return f"{f:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _clean_xml_text(s):
    """Verwijdert illegale XML 1.0 controlekarakters zodat Excel nooit een herstelmelding geeft."""
    if s is None:
        return ""
    s = str(s).replace("\r\n", "\n").replace("\r", "\n")
    return re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", s)


def _xml_escape(s):
    s = _clean_xml_text(s)
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def parse_fo_orderregels_xlsx(xlsx_path):
    """
    Leest een Dynamics 365 F&O 'Openstaande orderregels' Excel-bestand in.
    Ondersteunt:
      - dynamische sheet-paden (zoals xl/worksheets/sheet.xml in F&O i.p.v. sheet1.xml)
      - cellen zonder r="A1" attribuut (F&O export quirk)
      - sharedStrings én inlineStr
      - overslaan van eventuele lege witregels
      - oplopende sortering op Verkooporder met behoud van originele sub-volgorde
    """
    with zipfile.ZipFile(xlsx_path, "r") as z:
        names = set(z.namelist())
        shared_strings = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{{{NS_MAIN}}}si"):
                txt = "".join(t.text or "" for t in si.iter(f"{{{NS_MAIN}}}t"))
                shared_strings.append(txt)

        rels = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            for rel in rels_root:
                rels[rel.attrib.get("Id", "")] = rel.attrib.get("Target", "")

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        first_sheet = wb_root.find(f".//{{{NS_MAIN}}}sheets/{{{NS_MAIN}}}sheet")
        if first_sheet is None:
            raise ValueError("Geen tabblad gevonden in dit Excel-bestand.")

        rid = first_sheet.attrib.get(f"{{{NS_REL}}}id", "")
        target = rels.get(rid, "worksheets/sheet1.xml")
        if target.startswith("/"):
            sheet_path = target.lstrip("/")
        elif target.startswith("xl/"):
            sheet_path = target
        else:
            sheet_path = f"xl/{target}"

        if sheet_path not in names:
            # Fallback: eerste worksheet XML zoeken
            ws_candidates = [n for n in sorted(names) if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            if not ws_candidates:
                raise ValueError("Werkblad XML niet gevonden in het Excel-bestand.")
            sheet_path = ws_candidates[0]

        sh_root = ET.fromstring(z.read(sheet_path))
        raw_rows = []
        for row_el in sh_root.findall(f".//{{{NS_MAIN}}}sheetData/{{{NS_MAIN}}}row"):
            row_map = {}
            seq_col = 1
            for c_el in row_el.findall(f"{{{NS_MAIN}}}c"):
                ref = c_el.attrib.get("r", "")
                if ref:
                    m_col = re.match(r"([A-Za-z]+)", ref)
                    col_idx = _col_to_idx(m_col.group(1)) if m_col else seq_col
                else:
                    col_idx = seq_col
                seq_col = col_idx + 1

                ctype = c_el.attrib.get("t", "")
                v_el = c_el.find(f"{{{NS_MAIN}}}v")
                is_el = c_el.find(f"{{{NS_MAIN}}}is")

                val = ""
                if ctype == "s" and v_el is not None and v_el.text is not None:
                    s_idx = int(v_el.text)
                    val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                elif ctype == "inlineStr" and is_el is not None:
                    val = "".join(t.text or "" for t in is_el.iter(f"{{{NS_MAIN}}}t"))
                elif ctype == "str" and v_el is not None:
                    val = v_el.text or ""
                elif ctype == "b" and v_el is not None:
                    val = "JA" if v_el.text == "1" else "NEE"
                elif v_el is not None and v_el.text is not None:
                    val = v_el.text

                row_map[col_idx] = _clean_xml_text(val)

            if not row_map:
                continue
            max_c = max(row_map.keys())
            row_list = [row_map.get(i, "") for i in range(1, max_c + 1)]
            if any(str(x).strip() != "" for x in row_list):
                raw_rows.append(row_list)

    if len(raw_rows) < 2:
        raise ValueError("Het Excel-bestand bevat geen orderregels.")

    # Zoek header-rij (meestal rij 0)
    header_idx = 0
    for idx, r in enumerate(raw_rows[:5]):
        joined = " ".join(str(x).lower() for x in r)
        if ("aantal" in joined or "verkooporder" in joined or "kleur" in joined or "leveringsnaam" in joined):
            header_idx = idx
            break

    headers = [str(h).strip() for h in raw_rows[header_idx]]
    h_lower = [h.lower() for h in headers]

    def find_col(candidates, fallback_idx=None):
        for cand in candidates:
            for i, hl in enumerate(h_lower):
                if hl == cand:
                    return i
        for cand in candidates:
            for i, hl in enumerate(h_lower):
                if cand in hl:
                    return i
        return fallback_idx if (fallback_idx is not None and fallback_idx < len(headers)) else None

    col_lev = find_col(["leveringsnaam", "klantnaam", "klant", "naam"], 0)
    col_kleur = find_col(["kleur", "ral", "configuratie"], 1)
    col_tekst = find_col(["tekst", "omschrijving", "artikel", "productnaam"], 2)
    col_aantal = find_col(["aantal", "hoeveelheid", "qty", "stuks"], 3)
    col_klaar = find_col(["klaar gezet", "klaargezet", "gepickt"], 4)
    col_geladen = find_col(["geladen"], 5)
    col_prod = find_col(["productie", "opmerking", "status"], 6)
    col_vo = find_col(["verkooporder", "ordernummer", "order"], 7)
    col_klantref = find_col(["klantverwijzing", "referentie"], 8)
    col_bestel = find_col(["bestelopdracht van klant", "bestelopdracht", "klantorder", "po"], 9)

    def get_cell(row, idx):
        if idx is None or idx >= len(row):
            return ""
        return str(row[idx]).strip()

    parsed_rows = []
    for orig_pos, r in enumerate(raw_rows[header_idx + 1:]):
        lev = get_cell(r, col_lev)
        kleur = get_cell(r, col_kleur)
        tekst = get_cell(r, col_tekst)
        aantal_raw = get_cell(r, col_aantal)
        klaar = get_cell(r, col_klaar)
        geladen = get_cell(r, col_geladen)
        prod = get_cell(r, col_prod)
        vo = get_cell(r, col_vo)
        klantref = get_cell(r, col_klantref)
        bestel = get_cell(r, col_bestel)

        # Sla lege rijen of subtotaal-ruis over
        if not any([lev, kleur, tekst, vo, aantal_raw]):
            continue

        aantal = _parse_number(aantal_raw)
        is_retour = aantal < 0
        ral = resolve_ral_style(kleur)

        parsed_rows.append({
            "orig_pos": orig_pos,
            "leveringsnaam": lev,
            "kleur": kleur,
            "kleur_key": ral["kleur_key"],
            "ral_code": ral["ral_code"],
            "ral_bg": ral["bg_hex"],
            "ral_fg": ral["text_hex"],
            "ral_light": ral["is_light"],
            "tekst": tekst,
            "aantal": aantal,
            "aantal_str": format_qty(aantal),
            "klaar_gezet": klaar,
            "geladen": geladen,
            "productie": prod,
            "verkooporder": vo,
            "klantverwijzing": klantref,
            "bestelopdracht": bestel,
            "is_retour": is_retour,
            "niet_gelakt": False,
        })

    # Sorteer strikt oplopend op Verkooporder (laag -> hoog, oudste bovenaan),
    # met behoud van originele volgorde binnen dezelfde verkooporder.
    parsed_rows.sort(key=lambda x: (_natural_sort_key(x["verkooporder"]), x["orig_pos"]))

    # Stabiele row_id na sortering
    for idx, row in enumerate(parsed_rows, start=1):
        row["id"] = f"L{idx:04d}"

    # Unieke klanten/leveringsnamen samenvatten
    klanten = sorted({r["leveringsnaam"] for r in parsed_rows if r["leveringsnaam"]})
    klant_label = ", ".join(klanten[:3]) + (" ..." if len(klanten) > 3 else "") if klanten else "Openstaande orders"

    return {
        "source_filename": os.path.basename(xlsx_path),
        "loaded_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M"),
        "klant_label": klant_label,
        "klanten": klanten,
        "headers": headers,
        "opmerking": "",
        "rows": parsed_rows,
    }


# ==============================================================================
# STATE OPSLAG & 3-ROLLEN FILTERING
# ==============================================================================
def load_pakbon_state():
    if os.path.exists(PAKBON_STATE_PATH):
        try:
            with open(PAKBON_STATE_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and isinstance(data.get("rows"), list):
                return data
        except Exception:
            pass
    return None


def save_pakbon_state(state):
    os.makedirs(os.path.dirname(PAKBON_STATE_PATH), exist_ok=True)
    with open(PAKBON_STATE_PATH, "w", encoding="utf-8") as f:
        json.dump(state, f, ensure_ascii=False, indent=2)


def _with_color_spacers(rows, split_on_retour=False):
    """
    Voegt telkens een witregel (None) in wanneer de RAL-kleur verandert
    tussen twee opeenvolgende zichtbare rijen (en optioneel bij overgang levering <-> retour).
    Geen dubbele witregels, geen witregel vooraan of achteraan.
    """
    spaced = []
    prev = None
    for r in rows:
        if prev is not None:
            color_changed = prev["kleur_key"] != r["kleur_key"]
            retour_changed = split_on_retour and (prev["is_retour"] != r["is_retour"])
            if color_changed or retour_changed:
                spaced.append(None)
        spaced.append(r)
        prev = r
    return spaced


def build_role_views(rows):
    """
    Bouwt de 3 gescheiden weergaven uit de actuele lijst orderregels:
      - picker    : enkel positief & WEL gelakt (geen retours, geen niet-gelakte)
      - chauffeur : positief & WEL gelakt + ALLE negatieve retours (geen niet-gelakte)
      - nick      : ALLE regels (gelakt=geel, niet-gelakt=rood, retour=paars)
    """
    picker_raw = [r for r in rows if (not r["is_retour"]) and (not r.get("niet_gelakt"))]
    chauffeur_raw = [r for r in rows if r["is_retour"] or (not r.get("niet_gelakt"))]
    nick_raw = list(rows)

    retours = [r for r in rows if r["is_retour"]]
    niet_gelakt = [r for r in rows if (not r["is_retour"]) and r.get("niet_gelakt")]

    stats = {
        "totaal_regels": len(rows),
        "picker_regels": len(picker_raw),
        "picker_stuks": format_qty(sum(r["aantal"] for r in picker_raw)),
        "chauffeur_regels": len(chauffeur_raw),
        "chauffeur_lever_regels": len(picker_raw),
        "chauffeur_lever_stuks": format_qty(sum(r["aantal"] for r in picker_raw)),
        "retour_regels": len(retours),
        "retour_stuks": format_qty(sum(abs(r["aantal"]) for r in retours)),
        "niet_gelakt_regels": len(niet_gelakt),
        "niet_gelakt_stuks": format_qty(sum(r["aantal"] for r in niet_gelakt)),
    }

    return {
        "picker": _with_color_spacers(picker_raw, split_on_retour=False),
        "chauffeur": _with_color_spacers(chauffeur_raw, split_on_retour=True),
        "nick": _with_color_spacers(nick_raw, split_on_retour=False),
        "stats": stats,
    }


def _safe_filename_slug(text):
    slug = re.sub(r"[^A-Za-z0-9_-]+", "_", str(text or "Orders").strip())
    slug = slug.strip("_")
    return slug[:40] or "Orders"


VALID_PAKBON_ROLES = ("picker", "chauffeur", "nick")
ROLE_FILENAME_LABELS = {
    "picker": "Picker",
    "chauffeur": "Chauffeur",
    "nick": "Master",
}

# Vaste statiegeld-palletten onderaan Picker-, Chauffeur- en Master-lijsten
STATIEGELD_PALLET_ROWS = (
    ("P101150", "EUROPALLET", ""),
    ("P100200", "VDM-PALLET", "RAL 9005"),
    ("P100200", "VDM-PALLET", "RAL 6005"),
)


def normalize_pakbon_roles(roles):
    """
    Valideert en normaliseert een lijst met rol-sleutels in vaste volgorde
    ('picker', 'chauffeur', 'nick'). Accepteert ook alias 'master' voor 'nick'.
    """
    if roles is None:
        return list(VALID_PAKBON_ROLES)
    requested = set()
    for r in roles:
        key = str(r or "").strip().lower()
        if key == "master":
            key = "nick"
        if key in VALID_PAKBON_ROLES:
            requested.add(key)
    ordered = [r for r in VALID_PAKBON_ROLES if r in requested]
    if not ordered:
        raise ValueError("Selecteer minstens één lijst om af te drukken (Picker, Chauffeur of Master).")
    return ordered


def _format_role_filename_tag(roles):
    if len(roles) == 3:
        return "Alle3"
    return "_".join(ROLE_FILENAME_LABELS.get(r, r.capitalize()) for r in roles)


# ==============================================================================
# BULLETPROOF 3-TAB XLSX GENERATOR (STRIKT OOXML-CONFORM, 0 HERSTELMELDINGEN)
# ==============================================================================
class _XlsxStyleRegistry:
    """Beheert fonts, fills, borders, alignments en cellXfs met exacte counts."""

    def __init__(self):
        # Font 0: standaard Calibri 10pt zwart
        self.fonts = [
            {"name": "Calibri", "size": 10, "bold": False, "color": "1E293B"},
        ]
        self._font_map = {self._font_key(self.fonts[0]): 0}

        # Fills: index 0 = none, index 1 = gray125 (VERPLICHT door Excel!)
        self.fills = [
            {"type": "none", "rgb": None},
            {"type": "gray125", "rgb": None},
        ]
        self._fill_map = {("none", None): 0, ("gray125", None): 1}

        # Borders: 0 = geen rand, 1 = dunne grijze gridrand, 2 = header onderlijn, 3 = checkbox-kader, 4 = notice-kader
        self.borders = [
            "none",
            "thin_grid",
            "header",
            "box_dark",
            "notice_amber",
        ]

        # cellXfs: index 0 = verplichte standaardstijl (Normal)
        self.xfs = [
            {
                "numFmtId": 0,
                "fontId": 0,
                "fillId": 0,
                "borderId": 0,
                "horiz": None,
                "vert": "center",
                "wrap": False,
            }
        ]
        self._xf_map = {self._xf_key(self.xfs[0]): 0}

    @staticmethod
    def _font_key(f):
        return (f["name"], f["size"], f["bold"], f["color"])

    @staticmethod
    def _xf_key(x):
        return (x["numFmtId"], x["fontId"], x["fillId"], x["borderId"], x["horiz"], x["vert"], x["wrap"])

    def add_font(self, size=10, bold=False, color="1E293B", name="Calibri"):
        f = {"name": name, "size": size, "bold": bool(bold), "color": color.upper().lstrip("#")}
        k = self._font_key(f)
        if k not in self._font_map:
            self._font_map[k] = len(self.fonts)
            self.fonts.append(f)
        return self._font_map[k]

    def add_fill(self, rgb=None):
        if not rgb:
            return 0
        clean = rgb.upper().lstrip("#")
        if len(clean) == 6:
            clean = "FF" + clean
        k = ("solid", clean)
        if k not in self._fill_map:
            self._fill_map[k] = len(self.fills)
            self.fills.append({"type": "solid", "rgb": clean})
        return self._fill_map[k]

    def add_xf(self, font_id=0, fill_id=0, border_id=1, num_fmt_id=0, horiz=None, vert="center", wrap=False):
        x = {
            "numFmtId": num_fmt_id,
            "fontId": font_id,
            "fillId": fill_id,
            "borderId": border_id,
            "horiz": horiz,
            "vert": vert,
            "wrap": bool(wrap),
        }
        k = self._xf_key(x)
        if k not in self._xf_map:
            self._xf_map[k] = len(self.xfs)
            self.xfs.append(x)
        return self._xf_map[k]

    def to_xml(self):
        font_xml = []
        for f in self.fonts:
            b_tag = "<b/>" if f["bold"] else ""
            c_tag = f'<color rgb="FF{f["color"]}"/>'
            font_xml.append(
                f'<font>{b_tag}<sz val="{f["size"]}"/>{c_tag}<name val="{f["name"]}"/><family val="2"/></font>'
            )

        fill_xml = []
        for fl in self.fills:
            if fl["type"] == "none":
                fill_xml.append('<fill><patternFill patternType="none"/></fill>')
            elif fl["type"] == "gray125":
                fill_xml.append('<fill><patternFill patternType="gray125"/></fill>')
            else:
                fill_xml.append(
                    f'<fill><patternFill patternType="solid"><fgColor rgb="{fl["rgb"]}"/><bgColor indexed="64"/></patternFill></fill>'
                )

        border_xml = [
            "<border><left/><right/><top/><bottom/><diagonal/></border>",
            (
                '<border>'
                '<left style="thin"><color rgb="FFCBD5E1"/></left>'
                '<right style="thin"><color rgb="FFCBD5E1"/></right>'
                '<top style="thin"><color rgb="FFCBD5E1"/></top>'
                '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
                '<diagonal/></border>'
            ),
            (
                '<border>'
                '<left style="thin"><color rgb="FF94A3B8"/></left>'
                '<right style="thin"><color rgb="FF94A3B8"/></right>'
                '<top style="thin"><color rgb="FF0F172A"/></top>'
                '<bottom style="medium"><color rgb="FF0F172A"/></bottom>'
                '<diagonal/></border>'
            ),
            (
                '<border>'
                '<left style="thin"><color rgb="FF64748B"/></left>'
                '<right style="thin"><color rgb="FF64748B"/></right>'
                '<top style="thin"><color rgb="FF64748B"/></top>'
                '<bottom style="thin"><color rgb="FF64748B"/></bottom>'
                '<diagonal/></border>'
            ),
            (
                '<border>'
                '<left style="medium"><color rgb="FFD97706"/></left>'
                '<right style="thin"><color rgb="FFF59E0B"/></right>'
                '<top style="thin"><color rgb="FFF59E0B"/></top>'
                '<bottom style="medium"><color rgb="FFD97706"/></bottom>'
                '<diagonal/></border>'
            ),
        ]

        xf_xml = []
        for i, x in enumerate(self.xfs):
            attrs = [
                f'numFmtId="{x["numFmtId"]}"',
                f'fontId="{x["fontId"]}"',
                f'fillId="{x["fillId"]}"',
                f'borderId="{x["borderId"]}"',
                'xfId="0"',
            ]
            if i > 0:
                if x["numFmtId"] != 0:
                    attrs.append('applyNumberFormat="1"')
                attrs.append('applyFont="1"')
                attrs.append('applyFill="1"')
                attrs.append('applyBorder="1"')
                attrs.append('applyAlignment="1"')
            al_attrs = []
            if x["horiz"]:
                al_attrs.append(f'horizontal="{x["horiz"]}"')
            if x["vert"]:
                al_attrs.append(f'vertical="{x["vert"]}"')
            if x["wrap"]:
                al_attrs.append('wrapText="1"')
            if al_attrs:
                xf_xml.append(f'<xf {" ".join(attrs)}><alignment {" ".join(al_attrs)}/></xf>')
            else:
                xf_xml.append(f'<xf {" ".join(attrs)}/>')

        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<numFmts count="1">'
            '<numFmt numFmtId="164" formatCode="#,##0.##"/>'
            '</numFmts>'
            f'<fonts count="{len(font_xml)}">{"".join(font_xml)}</fonts>'
            f'<fills count="{len(fill_xml)}">{"".join(fill_xml)}</fills>'
            f'<borders count="{len(border_xml)}">{"".join(border_xml)}</borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{len(xf_xml)}">{"".join(xf_xml)}</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            '<dxfs count="0"/>'
            '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
            '</styleSheet>'
        )


class _SharedStringsBuilder:
    def __init__(self):
        self.strings = []
        self._map = {}
        self.total_count = 0

    def add(self, text):
        clean = _clean_xml_text(text)
        self.total_count += 1
        if clean not in self._map:
            self._map[clean] = len(self.strings)
            self.strings.append(clean)
        return self._map[clean]

    def to_xml(self):
        items = []
        for s in self.strings:
            esc = _xml_escape(s)
            preserve = ' xml:space="preserve"' if (s != s.strip() or "\n" in s or "  " in s) else ""
            items.append(f"<si><t{preserve}>{esc}</t></si>")
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            f'count="{self.total_count}" uniqueCount="{len(self.strings)}">'
            f'{"".join(items)}</sst>'
        )


def _estimate_row_height(texts_and_widths, min_h=20.0):
    max_lines = 1
    for txt, col_w in texts_and_widths:
        if not txt:
            continue
        usable = max(8, int(col_w * 0.92))
        lines = 0
        for para in str(txt).split("\n"):
            lines += max(1, math.ceil(len(para) / usable))
        if lines > max_lines:
            max_lines = lines
    return round(max(min_h, max_lines * 14.5 + 6.0), 1)


def generate_pakbon_xlsx(state, out_path=None):
    """
    Genereert een 100% Excel-valide .xlsx met 3 printklare tabbladen:
      1. Picker          (enkel gelakte positieve orders)
      2. Chauffeur       (gelakte leverorders + paarse retours)
      3. Overzicht Nick  (alles: geel = gelakt, rood = niet gelakt, paars = retour)
    """
    os.makedirs(PAKBON_OUT_DIR, exist_ok=True)
    if out_path is None:
        slug = _safe_filename_slug(state.get("klant_label", "Orders"))
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        out_path = os.path.join(PAKBON_OUT_DIR, f"Pakbon_{slug}_{stamp}.xlsx")

    rows = state.get("rows", [])
    views = build_role_views(rows)

    styles = _XlsxStyleRegistry()
    sst = _SharedStringsBuilder()

    # Herbruikbare fonts & fills
    f_hdr_white = styles.add_font(size=10, bold=True, color="FFFFFF")
    f_normal = styles.add_font(size=10, bold=False, color="1E293B")
    f_bold = styles.add_font(size=10, bold=True, color="0F172A")
    f_qty_dark = styles.add_font(size=11, bold=True, color="0F172A")
    f_qty_white = styles.add_font(size=11, bold=True, color="FFFFFF")
    f_purple_bold = styles.add_font(size=10, bold=True, color="581C87")
    f_red_bold = styles.add_font(size=10, bold=True, color="991B1B")
    f_green_bold = styles.add_font(size=10, bold=True, color="166534")
    f_white_bold = styles.add_font(size=10, bold=True, color="FFFFFF")

    fl_vdm_green = styles.add_fill("1B5E20")
    fl_chauf_blue = styles.add_fill("0F4C81")
    fl_nick_slate = styles.add_fill("334155")
    fl_yellow = styles.add_fill("FEF08A")
    fl_purple_solid = styles.add_fill("7C3AED")
    fl_purple_soft = styles.add_fill("F3E8FF")
    fl_red_solid = styles.add_fill("DC2626")
    fl_red_soft = styles.add_fill("FEE2E2")
    fl_green_soft = styles.add_fill("DCFCE7")
    fl_spacer = styles.add_fill("F8FAFC")
    fl_notice_amber = styles.add_fill("FFFBEB")
    f_notice = styles.add_font(size=11, bold=True, color="1E293B")

    xf_hdr_picker = styles.add_xf(font_id=f_hdr_white, fill_id=fl_vdm_green, border_id=2, horiz="left", wrap=True)
    xf_hdr_chauf = styles.add_xf(font_id=f_hdr_white, fill_id=fl_chauf_blue, border_id=2, horiz="left", wrap=True)
    xf_hdr_nick = styles.add_xf(font_id=f_hdr_white, fill_id=fl_nick_slate, border_id=2, horiz="left", wrap=True)

    xf_cell = styles.add_xf(font_id=f_normal, fill_id=0, border_id=1, horiz="left", wrap=True)
    xf_cell_center = styles.add_xf(font_id=f_normal, fill_id=0, border_id=1, horiz="center", wrap=True)
    xf_cell_bold = styles.add_xf(font_id=f_bold, fill_id=0, border_id=1, horiz="left", wrap=True)
    xf_checkbox = styles.add_xf(font_id=f_normal, fill_id=0, border_id=3, horiz="center", wrap=False)
    xf_qty_plain = styles.add_xf(font_id=f_qty_dark, fill_id=0, border_id=1, num_fmt_id=164, horiz="right")
    xf_qty_yellow = styles.add_xf(font_id=f_qty_dark, fill_id=fl_yellow, border_id=1, num_fmt_id=164, horiz="right")
    xf_qty_purple = styles.add_xf(font_id=f_qty_white, fill_id=fl_purple_solid, border_id=1, num_fmt_id=164, horiz="right")
    xf_qty_red = styles.add_xf(font_id=f_qty_white, fill_id=fl_red_solid, border_id=1, num_fmt_id=164, horiz="right")

    xf_row_purple = styles.add_xf(font_id=f_purple_bold, fill_id=fl_purple_soft, border_id=1, horiz="left", wrap=True)
    xf_row_purple_c = styles.add_xf(font_id=f_purple_bold, fill_id=fl_purple_soft, border_id=1, horiz="center", wrap=True)
    xf_badge_retour = styles.add_xf(font_id=f_white_bold, fill_id=fl_purple_solid, border_id=1, horiz="center", wrap=True)
    xf_badge_lever = styles.add_xf(font_id=f_green_bold, fill_id=fl_green_soft, border_id=1, horiz="center", wrap=True)
    xf_badge_gelakt = styles.add_xf(font_id=f_green_bold, fill_id=fl_yellow, border_id=1, horiz="center", wrap=True)
    xf_badge_rood = styles.add_xf(font_id=f_white_bold, fill_id=fl_red_solid, border_id=1, horiz="center", wrap=True)

    xf_row_red = styles.add_xf(font_id=f_red_bold, fill_id=fl_red_soft, border_id=1, horiz="left", wrap=True)
    xf_row_red_c = styles.add_xf(font_id=f_red_bold, fill_id=fl_red_soft, border_id=1, horiz="center", wrap=True)
    xf_spacer = styles.add_xf(font_id=f_normal, fill_id=fl_spacer, border_id=0, horiz="left")
    xf_notice = styles.add_xf(font_id=f_notice, fill_id=fl_notice_amber, border_id=4, horiz="left", vert="center", wrap=True)

    opmerking_clean = _clean_xml_text(state.get("opmerking") or "").strip()

    ral_xf_cache = {}

    def get_ral_xf(row):
        key = (row["ral_bg"], row["ral_fg"])
        if key not in ral_xf_cache:
            f_id = styles.add_font(size=10, bold=True, color=row["ral_fg"])
            fl_id = styles.add_fill(row["ral_bg"])
            ral_xf_cache[key] = styles.add_xf(font_id=f_id, fill_id=fl_id, border_id=3, horiz="center", wrap=True)
        return ral_xf_cache[key]

    def build_sheet_xml(sheet_idx, cols_spec, header_xf, data_rows):
        """
        cols_spec: [(header_label, width), ...]
        data_rows: list of dicts {"height": float, "cells": [(val, xf_idx, is_num), ...]}
        """
        num_cols = len(cols_spec)
        last_col = _idx_to_col(num_cols)
        has_notice = bool(opmerking_clean)
        hdr_row_num = 2 if has_notice else 1
        data_start_row = hdr_row_num + 1
        total_rows = hdr_row_num + len(data_rows)

        cols_xml = "<cols>" + "".join(
            f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
            for i, (_, w) in enumerate(cols_spec, start=1)
        ) + "</cols>"

        xml_rows = []
        merge_xml = ""
        if has_notice:
            notice_full = f"OPMERKING:   {opmerking_clean}"
            total_w = sum(w for _, w in cols_spec)
            notice_ht = _estimate_row_height([(notice_full, total_w)], min_h=28.0)
            n_cells = []
            for c_i in range(1, num_cols + 1):
                ref = f"{_idx_to_col(c_i)}1"
                if c_i == 1:
                    s_idx = sst.add(notice_full)
                    n_cells.append(f'<c r="{ref}" s="{xf_notice}" t="s"><v>{s_idx}</v></c>')
                else:
                    n_cells.append(f'<c r="{ref}" s="{xf_notice}"/>')
            xml_rows.append(f'<row r="1" ht="{notice_ht}" customHeight="1">{"".join(n_cells)}</row>')
            merge_xml = f'<mergeCells count="1"><mergeCell ref="A1:{last_col}1"/></mergeCells>'

        # Koprij
        hdr_cells = []
        for c_i, (h_label, _) in enumerate(cols_spec, start=1):
            ref = f"{_idx_to_col(c_i)}{hdr_row_num}"
            s_idx = sst.add(h_label)
            hdr_cells.append(f'<c r="{ref}" s="{header_xf}" t="s"><v>{s_idx}</v></c>')
        xml_rows.append(f'<row r="{hdr_row_num}" ht="24" customHeight="1">{"".join(hdr_cells)}</row>')

        # Data-rijen
        for r_offset, r_info in enumerate(data_rows, start=data_start_row):
            ht = r_info.get("height", 20.0)
            c_parts = []
            for c_i, (val, xf_idx, is_num) in enumerate(r_info["cells"], start=1):
                ref = f"{_idx_to_col(c_i)}{r_offset}"
                if val is None or val == "":
                    c_parts.append(f'<c r="{ref}" s="{xf_idx}"/>')
                elif is_num:
                    c_parts.append(f'<c r="{ref}" s="{xf_idx}"><v>{val}</v></c>')
                else:
                    s_idx = sst.add(str(val))
                    c_parts.append(f'<c r="{ref}" s="{xf_idx}" t="s"><v>{s_idx}</v></c>')
            xml_rows.append(f'<row r="{r_offset}" ht="{ht}" customHeight="1">{"".join(c_parts)}</row>')

        tab_sel = ' tabSelected="1"' if sheet_idx == 1 else ""
        top_left = f"A{data_start_row}"
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
            f'<dimension ref="A1:{last_col}{total_rows}"/>'
            f'<sheetViews><sheetView{tab_sel} workbookViewId="0">'
            f'<pane ySplit="{hdr_row_num}" topLeftCell="{top_left}" activePane="bottomLeft" state="frozen"/>'
            f'<selection pane="bottomLeft" activeCell="{top_left}" sqref="{top_left}"/>'
            '</sheetView></sheetViews>'
            '<sheetFormatPr defaultRowHeight="19"/>'
            f'{cols_xml}'
            f'<sheetData>{"".join(xml_rows)}</sheetData>'
            f'{merge_xml}'
            '<pageMargins left="0.35" right="0.35" top="0.45" bottom="0.45" header="0.2" footer="0.2"/>'
            '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
            '</worksheet>'
        )

    # ---- TAB 1: PICKER ----
    picker_cols = [
        ("Leveringsnaam", 15),
        ("Kleur", 14),
        ("Tekst", 44),
        ("Aantal", 10),
        ("Klaar gezet", 12),
        ("Verkooporder", 15),
        ("Klantverwijzing", 18),
        ("Bestelopdracht van klant", 22),
    ]
    picker_sheet_rows = []
    for item in views["picker"]:
        if item is None:
            picker_sheet_rows.append({
                "height": 10.0,
                "cells": [("", xf_spacer, False) for _ in picker_cols],
            })
        else:
            ht = _estimate_row_height([(item["tekst"], 44), (item["klantverwijzing"], 18), (item["bestelopdracht"], 22)], min_h=21.0)
            picker_sheet_rows.append({
                "height": ht,
                "cells": [
                    (item["leveringsnaam"], xf_cell, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_cell, False),
                    (item["aantal"], xf_qty_plain, True),
                    (item["klaar_gezet"], xf_checkbox, False),
                    (item["verkooporder"], xf_cell_bold, False),
                    (item["klantverwijzing"], xf_cell, False),
                    (item["bestelopdracht"], xf_cell, False),
                ],
            })

    # ---- TAB 2: CHAUFFEUR ----
    chauf_cols = [
        ("Type", 15),
        ("Leveringsnaam", 15),
        ("Kleur", 13),
        ("Tekst", 40),
        ("Aantal", 10),
        ("Geladen", 12),
        ("Verkooporder", 15),
        ("Klantverwijzing", 17),
        ("Bestelopdracht van klant", 21),
    ]
    chauf_sheet_rows = []
    for item in views["chauffeur"]:
        if item is None:
            chauf_sheet_rows.append({
                "height": 10.0,
                "cells": [("", xf_spacer, False) for _ in chauf_cols],
            })
        elif item["is_retour"]:
            ht = _estimate_row_height([(item["tekst"], 40), (item["klantverwijzing"], 17), (item["bestelopdracht"], 21)], min_h=22.0)
            chauf_sheet_rows.append({
                "height": ht,
                "cells": [
                    ("RETOUR OPHALEN", xf_badge_retour, False),
                    (item["leveringsnaam"], xf_row_purple, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_row_purple, False),
                    (item["aantal"], xf_qty_purple, True),
                    (item["geladen"], xf_checkbox, False),
                    (item["verkooporder"], xf_row_purple, False),
                    (item["klantverwijzing"], xf_row_purple, False),
                    (item["bestelopdracht"], xf_row_purple, False),
                ],
            })
        else:
            ht = _estimate_row_height([(item["tekst"], 40), (item["klantverwijzing"], 17), (item["bestelopdracht"], 21)], min_h=21.0)
            chauf_sheet_rows.append({
                "height": ht,
                "cells": [
                    ("LEVEREN", xf_badge_lever, False),
                    (item["leveringsnaam"], xf_cell, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_cell, False),
                    (item["aantal"], xf_qty_plain, True),
                    (item["geladen"], xf_checkbox, False),
                    (item["verkooporder"], xf_cell_bold, False),
                    (item["klantverwijzing"], xf_cell, False),
                    (item["bestelopdracht"], xf_cell, False),
                ],
            })

    # ---- TAB 3: OVERZICHT NICK ----
    nick_cols = [
        ("Status", 15),
        ("Leveringsnaam", 14),
        ("Kleur", 13),
        ("Tekst", 38),
        ("Aantal", 10),
        ("Klaar gezet", 11),
        ("Geladen", 10),
        ("Productie", 20),
        ("Verkooporder", 14),
        ("Klantverwijzing", 16),
        ("Bestelopdracht van klant", 20),
    ]
    nick_sheet_rows = []
    for item in views["nick"]:
        if item is None:
            nick_sheet_rows.append({
                "height": 10.0,
                "cells": [("", xf_spacer, False) for _ in nick_cols],
            })
        elif item["is_retour"]:
            ht = _estimate_row_height([(item["tekst"], 38), (item["productie"], 20)], min_h=22.0)
            nick_sheet_rows.append({
                "height": ht,
                "cells": [
                    ("RETOUR", xf_badge_retour, False),
                    (item["leveringsnaam"], xf_row_purple, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_row_purple, False),
                    (item["aantal"], xf_qty_purple, True),
                    (item["klaar_gezet"], xf_row_purple_c, False),
                    (item["geladen"], xf_row_purple_c, False),
                    (item["productie"], xf_row_purple, False),
                    (item["verkooporder"], xf_row_purple, False),
                    (item["klantverwijzing"], xf_row_purple, False),
                    (item["bestelopdracht"], xf_row_purple, False),
                ],
            })
        elif item.get("niet_gelakt"):
            ht = _estimate_row_height([(item["tekst"], 38), (item["productie"], 20)], min_h=22.0)
            nick_sheet_rows.append({
                "height": ht,
                "cells": [
                    ("NIET GELAKT", xf_badge_rood, False),
                    (item["leveringsnaam"], xf_row_red, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_row_red, False),
                    (item["aantal"], xf_qty_red, True),
                    (item["klaar_gezet"], xf_row_red_c, False),
                    (item["geladen"], xf_row_red_c, False),
                    (item["productie"], xf_row_red, False),
                    (item["verkooporder"], xf_row_red, False),
                    (item["klantverwijzing"], xf_row_red, False),
                    (item["bestelopdracht"], xf_row_red, False),
                ],
            })
        else:
            ht = _estimate_row_height([(item["tekst"], 38), (item["productie"], 20)], min_h=21.0)
            nick_sheet_rows.append({
                "height": ht,
                "cells": [
                    ("GELAKT / PICK", xf_badge_gelakt, False),
                    (item["leveringsnaam"], xf_cell, False),
                    (item["kleur"], get_ral_xf(item), False),
                    (item["tekst"], xf_cell, False),
                    (item["aantal"], xf_qty_yellow, True),
                    (item["klaar_gezet"], xf_cell_center, False),
                    (item["geladen"], xf_cell_center, False),
                    (item["productie"], xf_cell, False),
                    (item["verkooporder"], xf_cell_bold, False),
                    (item["klantverwijzing"], xf_cell, False),
                    (item["bestelopdracht"], xf_cell, False),
                ],
            })

    def append_pallet_rows_xlsx(target_rows, ncols, hdr_xf):
        """Voegt onderaan een overzichtelijk statiegeld-pallettentabelletje (5 kolommen, 3 rijen) toe."""
        target_rows.append({
            "height": 12.0,
            "cells": [("", xf_spacer, False) for _ in range(ncols)],
        })
        pallet_hdr = ["Artikel", "Omschrijving", "Configuratie", "Mee", "Retour"]
        hdr_cells = [(lbl, hdr_xf, False) for lbl in pallet_hdr]
        hdr_cells.extend(("", xf_spacer, False) for _ in range(max(0, ncols - 5)))
        target_rows.append({
            "height": 22.0,
            "cells": hdr_cells,
        })
        for art_nr, oms, cfg in STATIEGELD_PALLET_ROWS:
            if cfg:
                ral_st = resolve_ral_style(cfg)
                cfg_xf = get_ral_xf({"ral_bg": ral_st["bg_hex"], "ral_fg": ral_st["text_hex"]})
            else:
                cfg_xf = xf_cell_center
            p_cells = [
                (art_nr, xf_cell_bold, False),
                (oms, xf_cell, False),
                (cfg, cfg_xf, False),
                ("", xf_checkbox, False),
                ("", xf_checkbox, False),
            ]
            p_cells.extend(("", xf_spacer, False) for _ in range(max(0, ncols - 5)))
            target_rows.append({
                "height": 23.0,
                "cells": p_cells,
            })

    append_pallet_rows_xlsx(picker_sheet_rows, len(picker_cols), xf_hdr_picker)
    append_pallet_rows_xlsx(chauf_sheet_rows, len(chauf_cols), xf_hdr_chauf)
    append_pallet_rows_xlsx(nick_sheet_rows, len(nick_cols), xf_hdr_nick)

    sheet_defs = [
        ("Picker", picker_cols, xf_hdr_picker, picker_sheet_rows),
        ("Chauffeur", chauf_cols, xf_hdr_chauf, chauf_sheet_rows),
        ("Overzicht Nick", nick_cols, xf_hdr_nick, nick_sheet_rows),
    ]

    # Bouw eerst alle sheets zodat sst en styles volledig gevuld zijn
    sheet_xmls = []
    for idx, (s_name, s_cols, s_hdr_xf, s_rows) in enumerate(sheet_defs, start=1):
        sheet_xmls.append((s_name, build_sheet_xml(idx, s_cols, s_hdr_xf, s_rows)))

    now_iso = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
            '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
            '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
            '</Types>',
        )

        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
            '</Relationships>',
        )

        z.writestr(
            "docProps/core.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" '
            'xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            f'<dc:title>Pakbon &amp; Picklijst - {_xml_escape(state.get("klant_label", ""))}</dc:title>'
            '<dc:creator>VDM Studio</dc:creator>'
            f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
            f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
            '</cp:coreProperties>',
        )

        z.writestr(
            "docProps/app.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>VDM Studio</Application>'
            '<HeadingPairs><vt:vector size="2" baseType="variant">'
            '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>'
            '<vt:variant><vt:i4>3</vt:i4></vt:variant>'
            '</vt:vector></HeadingPairs>'
            '<TitlesOfParts><vt:vector size="3" baseType="lpstr">'
            '<vt:lpstr>Picker</vt:lpstr>'
            '<vt:lpstr>Chauffeur</vt:lpstr>'
            '<vt:lpstr>Overzicht Nick</vt:lpstr>'
            '</vt:vector></TitlesOfParts>'
            '</Properties>',
        )

        z.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
            '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
            '</Relationships>',
        )

        print_rows_ref = "$1:$2" if opmerking_clean else "$1:$1"
        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000" activeTab="0"/></bookViews>'
            '<sheets>'
            '<sheet name="Picker" sheetId="1" r:id="rId1"/>'
            '<sheet name="Chauffeur" sheetId="2" r:id="rId2"/>'
            '<sheet name="Overzicht Nick" sheetId="3" r:id="rId3"/>'
            '</sheets>'
            '<definedNames>'
            f'<definedName name="_xlnm.Print_Titles" localSheetId="0">\'Picker\'!{print_rows_ref}</definedName>'
            f'<definedName name="_xlnm.Print_Titles" localSheetId="1">\'Chauffeur\'!{print_rows_ref}</definedName>'
            f'<definedName name="_xlnm.Print_Titles" localSheetId="2">\'Overzicht Nick\'!{print_rows_ref}</definedName>'
            '</definedNames>'
            '</workbook>',
        )

        z.writestr("xl/styles.xml", styles.to_xml())
        z.writestr("xl/sharedStrings.xml", sst.to_xml())

        for idx, (_, xml_str) in enumerate(sheet_xmls, start=1):
            z.writestr(f"xl/worksheets/sheet{idx}.xml", xml_str)

    return out_path


# ==============================================================================
# PURE-PYTHON PRINTKLARE VECTOR PDF GENERATOR (A4 LANDSCAPE, ZERO DEPENDENCIES)
# ==============================================================================
# Gemiddelde tekenbreedte-tabel voor standaard Helvetica (WinAnsi),
# voldoende accuraat voor nette wrapping & rechts uitlijnen.
_HELV_NARROW = set("ijlI1.,;:'|!()[]tf ")
_HELV_WIDE = set("MWmwGOQ@#%&")


def _pdf_hex_to_rgb(hex_str):
    h = (hex_str or "FFFFFF").lstrip("#")
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


def _pdf_sanitize_winansi(text):
    """Zet tekst veilig om naar WinAnsiEncoding (cp1252) voor PDF Type1 Helvetica."""
    s = _clean_xml_text(text)
    repl = {
        "\u2013": "-", "\u2014": "-", "\u2018": "'", "\u2019": "'",
        "\u201c": '"', "\u201d": '"', "\u2022": "-", "\u00a0": " ",
        "\u2713": "OK", "\u2714": "OK", "\u2715": "X", "\u2716": "X",
        "\u21a9": "<-", "\u2610": "[ ]",
    }
    for k, v in repl.items():
        s = s.replace(k, v)
    return s


def _pdf_escape_bytes(text):
    s = _pdf_sanitize_winansi(text)
    raw = s.encode("cp1252", errors="replace")
    out = bytearray()
    for b in raw:
        if b in (ord("\\"), ord("("), ord(")")):
            out.append(ord("\\"))
            out.append(b)
        elif b < 32 or b > 126:
            out.extend(f"\\{b:03o}".encode("ascii"))
        else:
            out.append(b)
    return out.decode("ascii")


def _pdf_text_width(text, font_size, bold=False):
    s = _pdf_sanitize_winansi(text)
    factor = 1.12 if bold else 1.05
    total = 0.0
    for ch in s:
        if ch in _HELV_NARROW:
            total += 0.30
        elif ch in _HELV_WIDE:
            total += 0.82
        elif ch.isupper():
            total += 0.68
        elif ch.isdigit():
            total += 0.57
        else:
            total += 0.53
    return total * font_size * factor


def _pdf_wrap_text(text, max_width, font_size, bold=False):
    """Breekt tekst (incl. expliciete newlines) netjes af binnen max_width."""
    s = _pdf_sanitize_winansi(text).strip()
    if not s:
        return [""]
    lines = []
    for para in s.split("\n"):
        para = para.strip()
        if not para:
            lines.append("")
            continue
        words = para.split(" ")
        cur = ""
        for w in words:
            if not cur:
                cand = w
            else:
                cand = cur + " " + w
            if _pdf_text_width(cand, font_size, bold) <= max_width:
                cur = cand
            else:
                if cur:
                    lines.append(cur)
                # Woord zelf langer dan kolombreedte -> hard afbreken
                if _pdf_text_width(w, font_size, bold) > max_width:
                    chunk = ""
                    for ch in w:
                        if _pdf_text_width(chunk + ch, font_size, bold) <= max_width or not chunk:
                            chunk += ch
                        else:
                            lines.append(chunk)
                            chunk = ch
                    cur = chunk
                else:
                    cur = w
        if cur:
            lines.append(cur)
    return lines or [""]


class _PdfCanvas:
    """Minimalistische maar haarscherpe vector-PDF writer (PDF 1.4, FlateDecode, A4 Landscape)."""

    PAGE_W = 841.89
    PAGE_H = 595.28

    def __init__(self):
        self.pages = []  # lijst van command-lists per pagina
        self._cur = None

    def new_page(self):
        self._cur = []
        self.pages.append(self._cur)

    def rect(self, x, y_top, w, h, fill_hex=None, stroke_hex=None, line_w=0.6):
        """Tekent rechthoek waarbij y_top gemeten wordt vanaf de BOVENKANT van de pagina."""
        y_pdf = self.PAGE_H - y_top - h
        cmds = ["q"]
        if fill_hex:
            r, g, b = _pdf_hex_to_rgb(fill_hex)
            cmds.append(f"{r:.4f} {g:.4f} {b:.4f} rg")
        if stroke_hex:
            r, g, b = _pdf_hex_to_rgb(stroke_hex)
            cmds.append(f"{r:.4f} {g:.4f} {b:.4f} RG")
            cmds.append(f"{line_w:.2f} w")
        cmds.append(f"{x:.2f} {y_pdf:.2f} {w:.2f} {h:.2f} re")
        if fill_hex and stroke_hex:
            cmds.append("B")
        elif fill_hex:
            cmds.append("f")
        elif stroke_hex:
            cmds.append("S")
        cmds.append("Q")
        self._cur.append(" ".join(cmds))

    def line(self, x1, y1_top, x2, y2_top, stroke_hex="CBD5E1", line_w=0.6):
        r, g, b = _pdf_hex_to_rgb(stroke_hex)
        y1 = self.PAGE_H - y1_top
        y2 = self.PAGE_H - y2_top
        self._cur.append(
            f"q {r:.4f} {g:.4f} {b:.4f} RG {line_w:.2f} w {x1:.2f} {y1:.2f} m {x2:.2f} {y2:.2f} l S Q"
        )

    def text(self, x, y_baseline_top, txt, size=9, bold=False, color_hex="1E293B", align="left", box_w=None):
        """Tekent tekst op y_baseline_top (gemeten vanaf bovenkant pagina)."""
        if not txt:
            return
        font_ref = "/F2" if bold else "/F1"
        r, g, b = _pdf_hex_to_rgb(color_hex)
        tw = _pdf_text_width(txt, size, bold)
        draw_x = x
        if align == "center" and box_w is not None:
            draw_x = x + max(0.0, (box_w - tw) / 2.0)
        elif align == "right" and box_w is not None:
            draw_x = x + max(0.0, box_w - tw)
        y_pdf = self.PAGE_H - y_baseline_top
        esc = _pdf_escape_bytes(txt)
        self._cur.append(
            f"q BT {font_ref} {size:.2f} Tf {r:.4f} {g:.4f} {b:.4f} rg "
            f"1 0 0 1 {draw_x:.2f} {y_pdf:.2f} Tm ({esc}) Tj ET Q"
        )

    def write_pdf(self, out_path):
        objects = []  # index 0 -> obj 1

        def add_obj(data_bytes):
            objects.append(data_bytes)
            return len(objects)

        # Obj 1: Catalog (placeholder)
        catalog_id = add_obj(b"")
        # Obj 2: Pages (placeholder)
        pages_id = add_obj(b"")
        # Obj 3: Helvetica Regular
        f1_id = add_obj(
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"
        )
        # Obj 4: Helvetica Bold
        f2_id = add_obj(
            b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>"
        )

        page_ids = []
        for cmds in self.pages:
            stream_raw = "\n".join(cmds).encode("ascii")
            stream_comp = zlib.compress(stream_raw, level=6)
            content_obj = (
                f"<< /Length {len(stream_comp)} /Filter /FlateDecode >>\nstream\n".encode("ascii")
                + stream_comp
                + b"\nendstream"
            )
            content_id = add_obj(content_obj)
            page_obj = (
                f"<< /Type /Page /Parent {pages_id} 0 R "
                f"/MediaBox [0 0 {self.PAGE_W:.2f} {self.PAGE_H:.2f}] "
                f"/Resources << /Font << /F1 {f1_id} 0 R /F2 {f2_id} 0 R >> >> "
                f"/Contents {content_id} 0 R >>"
            ).encode("ascii")
            page_ids.append(add_obj(page_obj))

        kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
        objects[pages_id - 1] = (
            f"<< /Type /Pages /Kids [{kids_str}] /Count {len(page_ids)} >>"
        ).encode("ascii")
        objects[catalog_id - 1] = (
            f"<< /Type /Catalog /Pages {pages_id} 0 R >>"
        ).encode("ascii")

        buf = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
        offsets = [0]
        for idx, obj_bytes in enumerate(objects, start=1):
            offsets.append(len(buf))
            buf.extend(f"{idx} 0 obj\n".encode("ascii"))
            buf.extend(obj_bytes)
            buf.extend(b"\nendobj\n")

        xref_pos = len(buf)
        buf.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
        buf.extend(b"0000000000 65535 f \n")
        for off in offsets[1:]:
            buf.extend(f"{off:010d} 00000 n \n".encode("ascii"))

        buf.extend(
            (
                f"trailer\n<< /Size {len(objects) + 1} /Root {catalog_id} 0 R >>\n"
                f"startxref\n{xref_pos}\n%%EOF\n"
            ).encode("ascii")
        )

        os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
        with open(out_path, "wb") as f:
            f.write(buf)


def generate_pakbon_pdf(state, out_path=None, roles=None):
    """
    Genereert een strakke, printklare A4 Landscape PDF met een vrij te kiezen
    selectie uit de 3 overzichten:
      - Picker (Magazijn Picklijst)
      - Chauffeur (Laad- & Retourlijst)
      - Overzicht Nick / Master (Master Controle)
    Elke gekozen rol start op een nieuwe pagina zodat Nick direct kan printen en uitdelen.
    Indien state['opmerking'] ingevuld is, verschijnt die bovenaan in een opvallende Notice-box.
    """
    os.makedirs(PAKBON_OUT_DIR, exist_ok=True)
    roles = normalize_pakbon_roles(roles)

    if out_path is None:
        slug = _safe_filename_slug(state.get("klant_label", "Orders"))
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
        role_tag = _format_role_filename_tag(roles)
        out_path = os.path.join(PAKBON_OUT_DIR, f"Pakbon_{slug}_{role_tag}_{stamp}.pdf")

    rows = state.get("rows", [])
    views = build_role_views(rows)
    stats = views["stats"]
    klant_label = state.get("klant_label", "Openstaande orders")
    opmerking = _clean_xml_text(state.get("opmerking") or "").strip()
    now_str = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")

    MARGIN_X = 22.0
    MARGIN_TOP = 18.0
    FOOTER_H = 20.0
    CONTENT_W = _PdfCanvas.PAGE_W - 2 * MARGIN_X  # ~797.89 pt
    MAX_Y = _PdfCanvas.PAGE_H - MARGIN_TOP - FOOTER_H  # ~557.28 pt

    pdf = _PdfCanvas()
    page_meta = []  # [(role_title, role_badge, accent_hex)]

    def draw_banner(role_title, role_badge, accent_hex, subtitle_text, pills):
        # Bovenste kleurige headerbalk
        pdf.rect(MARGIN_X, MARGIN_TOP, CONTENT_W, 38.0, fill_hex=accent_hex)
        # VDM merkblok links
        pdf.rect(MARGIN_X + 9, MARGIN_TOP + 7, 40, 24, fill_hex="FFFFFF")
        pdf.text(MARGIN_X + 9, MARGIN_TOP + 23.0, "VDM", size=11.5, bold=True, color_hex=accent_hex, align="center", box_w=40)
        # Titel + subtitel
        pdf.text(MARGIN_X + 58, MARGIN_TOP + 18, f"{role_title}  -  {klant_label}", size=12.5, bold=True, color_hex="FFFFFF")
        pdf.text(MARGIN_X + 58, MARGIN_TOP + 30.5, subtitle_text, size=8.0, bold=False, color_hex="E2E8F0")
        # Rol-badge rechts
        badge_w = 112.0
        pdf.rect(MARGIN_X + CONTENT_W - badge_w - 9, MARGIN_TOP + 8, badge_w, 22, fill_hex="FFFFFF")
        pdf.text(
            MARGIN_X + CONTENT_W - badge_w - 9,
            MARGIN_TOP + 22.5,
            role_badge,
            size=9.5,
            bold=True,
            color_hex=accent_hex,
            align="center",
            box_w=badge_w,
        )

        # Samenvattingsbalk onder header
        bar_y = MARGIN_TOP + 42.0
        pdf.rect(MARGIN_X, bar_y, CONTENT_W, 20.0, fill_hex="F8FAFC", stroke_hex="CBD5E1", line_w=0.5)
        px = MARGIN_X + 7.0
        for p_label, p_bg, p_fg in pills:
            pw = _pdf_text_width(p_label, 7.8, bold=True) + 18.0
            pdf.rect(px, bar_y + 3.0, pw, 14.0, fill_hex=p_bg, stroke_hex="CBD5E1", line_w=0.4)
            pdf.text(px, bar_y + 12.6, p_label, size=7.8, bold=True, color_hex=p_fg, align="center", box_w=pw)
            px += pw + 7.0

        pdf.text(
            MARGIN_X + CONTENT_W - 148,
            bar_y + 13.0,
            f"Gegenereerd: {now_str}",
            size=7.8,
            color_hex="475569",
            align="right",
            box_w=140,
        )
        return bar_y + 24.0

    def draw_notice_box(y, note_text):
        """Tekent een opvallende, contrastrijke Notice-box met Nicks opmerking boven de tabel."""
        accent_w = 5.0
        badge_x = MARGIN_X + 13.0
        badge_w = 76.0
        badge_h = 15.5
        text_x = badge_x + badge_w + 11.0
        text_max_w = CONTENT_W - (text_x - MARGIN_X) - 12.0
        note_font_sz = 10.0
        note_line_h = 13.0

        note_lines = _pdf_wrap_text(note_text, text_max_w, note_font_sz, bold=True)
        if len(note_lines) > 10:
            note_lines = note_lines[:9] + [note_lines[9].rstrip() + " ..."]

        n_lines = len(note_lines)
        vis_text_h = (n_lines - 1) * note_line_h + 8.4
        box_h = max(27.0, n_lines * note_line_h + 14.0)

        # Amber callout-achtergrond + rand + dikke linker accentbalk
        pdf.rect(MARGIN_X, y, CONTENT_W, box_h, fill_hex="FFFBEB", stroke_hex="F59E0B", line_w=0.9)
        pdf.rect(MARGIN_X, y, accent_w, box_h, fill_hex="D97706")

        first_base_y = y + (box_h - vis_text_h) / 2.0 + 7.7
        if n_lines == 1:
            badge_y = y + (box_h - badge_h) / 2.0
        else:
            badge_y = max(y + 5.5, first_base_y - 11.2)

        pdf.rect(badge_x, badge_y, badge_w, badge_h, fill_hex="B45309")
        pdf.text(
            badge_x,
            badge_y + 10.6,
            "OPMERKING",
            size=7.8,
            bold=True,
            color_hex="FFFFFF",
            align="center",
            box_w=badge_w,
        )

        for li, ln in enumerate(note_lines):
            pdf.text(
                text_x,
                first_base_y + li * note_line_h,
                ln,
                size=note_font_sz,
                bold=True,
                color_hex="1E293B",
            )

        return y + box_h + 5.0

    def draw_table_header(y, col_defs, hdr_hex):
        h = 18.5
        x = MARGIN_X
        for label, w, align in col_defs:
            pdf.rect(x, y, w, h, fill_hex=hdr_hex, stroke_hex="0F172A", line_w=0.5)
            pad = 4.0
            pdf.text(x + pad, y + 12.2, label, size=8.0, bold=True, color_hex="FFFFFF", align=align, box_w=w - 2 * pad)
            x += w
        return y + h

    def draw_checkbox(x, y, w, h):
        sz = 10.5
        bx = x + (w - sz) / 2.0
        by = y + (h - sz) / 2.0
        pdf.rect(bx, by, sz, sz, fill_hex="FFFFFF", stroke_hex="334155", line_w=0.8)

    def render_section(role_key):
        if role_key == "picker":
            role_title = "MAGAZIJN PICKLIJST"
            role_badge = "PICKER"
            accent_hex = "1B5E20"
            subtitle = "Enkel gelakte bestellingen om te picken (volgorde: oudste verkooporder eerst, witregel per RAL-kleur)"
            pills = [
                (f"Te picken: {stats['picker_regels']} regels ({stats['picker_stuks']} stuks)", "DCFCE7", "166534"),
                ("Retours & niet-gelakte regels zijn automatisch weggelaten", "F1F5F9", "334155"),
            ]
            col_defs = [
                ("Leveringsnaam", 72, "left"),
                ("Kleur", 74, "center"),
                ("Tekst / Omschrijving", 272, "left"),
                ("Aantal", 52, "right"),
                ("Klaar gezet", 54, "center"),
                ("Verkooporder", 78, "left"),
                ("Klantverwijzing", 92, "left"),
                ("Bestelopdracht", 103.89, "left"),
            ]
            items = views["picker"]

        elif role_key == "chauffeur":
            role_title = "CHAUFFEURS- & RETOURLIJST"
            role_badge = "CHAUFFEUR"
            accent_hex = "0F4C81"
            subtitle = "Alle gepickte leveringen + PAARSE retours die bij de klant moeten worden opgehaald"
            pills = [
                (f"Te leveren: {stats['chauffeur_lever_regels']} regels ({stats['chauffeur_lever_stuks']} stuks)", "DCFCE7", "166534"),
                (f"RETOUR OPHALEN: {stats['retour_regels']} regels ({stats['retour_stuks']} stuks)", "7C3AED", "FFFFFF"),
            ]
            col_defs = [
                ("Actie", 64, "center"),
                ("Klant", 62, "left"),
                ("Kleur", 68, "center"),
                ("Tekst / Omschrijving", 252, "left"),
                ("Aantal", 48, "right"),
                ("Geladen", 46, "center"),
                ("Verkooporder", 74, "left"),
                ("Klantverwijzing", 84, "left"),
                ("Bestelopdracht", 99.89, "left"),
            ]
            items = views["chauffeur"]

        else:  # nick
            role_title = "MASTER OVERZICHT (CONTROLE)"
            role_badge = "NICK"
            accent_hex = "334155"
            subtitle = "Volledige F&O-lijst met status: GEEL = Gelakt/Pick  |  ROOD = Niet gelakt (verborgen)  |  PAARS = Retour"
            pills = [
                (f"Gelakt/Pick: {stats['picker_regels']} ({stats['picker_stuks']} st)", "FEF08A", "1E293B"),
                (f"Niet gelakt: {stats['niet_gelakt_regels']} ({stats['niet_gelakt_stuks']} st)", "DC2626", "FFFFFF"),
                (f"Retours: {stats['retour_regels']} ({stats['retour_stuks']} st)", "7C3AED", "FFFFFF"),
            ]
            col_defs = [
                ("Status", 62, "center"),
                ("Klant", 54, "left"),
                ("Kleur", 62, "center"),
                ("Tekst / Omschrijving", 238, "left"),
                ("Aantal", 44, "right"),
                ("Klaar", 28, "center"),
                ("Gel.", 28, "center"),
                ("Productie", 86, "left"),
                ("Verkooporder", 66, "left"),
                ("Klantverw.", 62, "left"),
                ("Bestelopdracht", 67.89, "left"),
            ]
            items = views["nick"]

        def start_section_page(include_table_header=True, include_notice=False):
            pdf.new_page()
            page_meta.append((role_title, role_badge, accent_hex))
            y0 = draw_banner(role_title, role_badge, accent_hex, subtitle, pills)
            if include_notice and opmerking:
                y0 = draw_notice_box(y0, opmerking)
            if include_table_header:
                return draw_table_header(y0, col_defs, accent_hex)
            return y0

        y = start_section_page(include_table_header=True, include_notice=True)

        if not items:
            pdf.rect(MARGIN_X, y, CONTENT_W, 28, fill_hex="F8FAFC", stroke_hex="CBD5E1", line_w=0.5)
            pdf.text(MARGIN_X + 10, y + 18, "Geen orderregels in dit overzicht.", size=9.0, color_hex="64748B")
            y += 28
        else:
            for item in items:
                if item is None:
                    # Witregel tussen verschillende RAL-kleuren
                    spacer_h = 6.0 if role_key == "nick" else 7.0
                    if y + spacer_h > MAX_Y:
                        y = start_section_page(include_table_header=True)
                    else:
                        pdf.rect(MARGIN_X, y, CONTENT_W, spacer_h, fill_hex="F8FAFC", stroke_hex="E2E8F0", line_w=0.4)
                        y += spacer_h
                    continue

                # Bouw cel-inhoud + opmaak voor deze rol
                is_ret = item["is_retour"]
                is_ng = bool(item.get("niet_gelakt"))
                row_bg = "F3E8FF" if is_ret else ("FEE2E2" if is_ng else "FFFFFF")
                row_fg = "4C1D95" if is_ret else ("991B1B" if is_ng else "1E293B")

                if role_key == "picker":
                    cells_spec = [
                        (item["leveringsnaam"], row_bg, row_fg, False, "left", False),
                        (item["kleur"], item["ral_bg"], item["ral_fg"], True, "center", False),
                        (item["tekst"], row_bg, row_fg, False, "left", False),
                        (item["aantal_str"], row_bg, "0F172A", True, "right", False),
                        (item["klaar_gezet"], row_bg, row_fg, False, "center", True),
                        (item["verkooporder"], row_bg, "0F172A", True, "left", False),
                        (item["klantverwijzing"], row_bg, row_fg, False, "left", False),
                        (item["bestelopdracht"], row_bg, row_fg, False, "left", False),
                    ]
                elif role_key == "chauffeur":
                    act_txt = "RETOUR" if is_ret else "LEVEREN"
                    act_bg = "7C3AED" if is_ret else "DCFCE7"
                    act_fg = "FFFFFF" if is_ret else "166534"
                    qty_bg = "7C3AED" if is_ret else row_bg
                    qty_fg = "FFFFFF" if is_ret else "0F172A"
                    cells_spec = [
                        (act_txt, act_bg, act_fg, True, "center", False),
                        (item["leveringsnaam"], row_bg, row_fg, is_ret, "left", False),
                        (item["kleur"], item["ral_bg"], item["ral_fg"], True, "center", False),
                        (item["tekst"], row_bg, row_fg, is_ret, "left", False),
                        (item["aantal_str"], qty_bg, qty_fg, True, "right", False),
                        (item["geladen"], row_bg, row_fg, False, "center", True),
                        (item["verkooporder"], row_bg, row_fg if is_ret else "0F172A", True, "left", False),
                        (item["klantverwijzing"], row_bg, row_fg, False, "left", False),
                        (item["bestelopdracht"], row_bg, row_fg, False, "left", False),
                    ]
                else:  # nick
                    if is_ret:
                        st_txt, st_bg, st_fg = "RETOUR", "7C3AED", "FFFFFF"
                        qty_bg, qty_fg = "7C3AED", "FFFFFF"
                    elif is_ng:
                        st_txt, st_bg, st_fg = "NIET GELAKT", "DC2626", "FFFFFF"
                        qty_bg, qty_fg = "DC2626", "FFFFFF"
                    else:
                        st_txt, st_bg, st_fg = "GELAKT", "FEF08A", "1E293B"
                        qty_bg, qty_fg = "FEF08A", "0F172A"
                    cells_spec = [
                        (st_txt, st_bg, st_fg, True, "center", False),
                        (item["leveringsnaam"], row_bg, row_fg, False, "left", False),
                        (item["kleur"], item["ral_bg"], item["ral_fg"], True, "center", False),
                        (item["tekst"], row_bg, row_fg, False, "left", False),
                        (item["aantal_str"], qty_bg, qty_fg, True, "right", False),
                        (item["klaar_gezet"], row_bg, row_fg, False, "center", False),
                        (item["geladen"], row_bg, row_fg, False, "center", False),
                        (item["productie"], row_bg, row_fg, False, "left", False),
                        (item["verkooporder"], row_bg, row_fg if (is_ret or is_ng) else "0F172A", True, "left", False),
                        (item["klantverwijzing"], row_bg, row_fg, False, "left", False),
                        (item["bestelopdracht"], row_bg, row_fg, False, "left", False),
                    ]

                # Bereken benodigde rijhoogte op basis van tekst-wrapping
                font_sz = 8.0 if role_key != "nick" else 7.4
                line_h = font_sz + 2.2
                wrapped_cols = []
                max_lines = 1
                for (_, col_w, _), (c_txt, _, _, c_bold, _, is_cb) in zip(col_defs, cells_spec):
                    if is_cb and not c_txt:
                        w_lines = [""]
                    else:
                        w_lines = _pdf_wrap_text(c_txt, col_w - 8.0, font_sz, bold=c_bold)
                    wrapped_cols.append(w_lines)
                    if len(w_lines) > max_lines:
                        max_lines = len(w_lines)

                min_rh = 16.5 if role_key == "nick" else 17.5
                row_h = max(min_rh, max_lines * line_h + 6.0)

                # Pagina-overgang indien rij niet meer past
                if y + row_h > MAX_Y:
                    y = start_section_page(include_table_header=True)

                x = MARGIN_X
                for (_, col_w, _), (c_txt, c_bg, c_fg, c_bold, c_align, is_cb), w_lines in zip(col_defs, cells_spec, wrapped_cols):
                    border_col = "64748B" if (c_bg not in ("FFFFFF", "F3E8FF", "FEE2E2")) else "CBD5E1"
                    pdf.rect(x, y, col_w, row_h, fill_hex=c_bg, stroke_hex=border_col, line_w=0.45)
                    if is_cb and not c_txt:
                        draw_checkbox(x, y, col_w, row_h)
                    else:
                        block_h = len(w_lines) * line_h
                        start_y = y + (row_h - block_h) / 2.0 + font_sz - 1.0
                        for li, ln in enumerate(w_lines):
                            pdf.text(
                                x + 4.0,
                                start_y + li * line_h,
                                ln,
                                size=font_sz,
                                bold=c_bold,
                                color_hex=c_fg,
                                align=c_align,
                                box_w=col_w - 8.0,
                            )
                    x += col_w
                y += row_h

        # Statiegeld-pallettentabel onderaan ELKE lijst (Picker, Chauffeur én Master)
        pallet_cols = [
            ("Artikel", 78.0, "left"),
            ("Omschrijving", 148.0, "left"),
            ("Configuratie", 96.0, "center"),
            ("Mee", 88.0, "center"),
            ("Retour", 88.0, "center"),
        ]
        pallet_table_w = sum(w for _, w, _ in pallet_cols)
        pallet_title_h = 15.5
        pallet_hdr_h = 17.5
        pallet_row_h = 21.0
        pallet_block_h = pallet_title_h + pallet_hdr_h + len(STATIEGELD_PALLET_ROWS) * pallet_row_h

        if y + 8.0 + pallet_block_h > MAX_Y:
            y = start_section_page(include_table_header=False)
        else:
            y += 8.0

        # Titelbalk boven pallettentabel
        pdf.rect(MARGIN_X, y, pallet_table_w, pallet_title_h, fill_hex="F1F5F9", stroke_hex="94A3B8", line_w=0.5)
        pdf.text(
            MARGIN_X + 6.0,
            y + 10.8,
            "STATIEGELD-PALLETTEN (TELLING LADEN & RETOUR)",
            size=7.6,
            bold=True,
            color_hex="1E293B",
        )
        y += pallet_title_h

        # Kolomkoppen pallettentabel
        px = MARGIN_X
        for p_lbl, p_w, p_align in pallet_cols:
            pdf.rect(px, y, p_w, pallet_hdr_h, fill_hex=accent_hex, stroke_hex="0F172A", line_w=0.5)
            pdf.text(
                px + 5.0,
                y + 11.6,
                p_lbl,
                size=7.8,
                bold=True,
                color_hex="FFFFFF",
                align=p_align,
                box_w=p_w - 10.0,
            )
            px += p_w
        y += pallet_hdr_h

        # 3 vaste palletrijen met RAL-kleurbadge + ruime schrijfvakken voor Mee & Retour
        for art_nr, oms, cfg in STATIEGELD_PALLET_ROWS:
            ral_st = resolve_ral_style(cfg) if cfg else None
            cfg_bg = ral_st["bg_hex"] if ral_st else "FFFFFF"
            cfg_fg = ral_st["text_hex"] if ral_st else "1E293B"
            row_cells = [
                (art_nr, "FFFFFF", "0F172A", True, "left", "CBD5E1", 0.45),
                (oms, "FFFFFF", "1E293B", False, "left", "CBD5E1", 0.45),
                (cfg, cfg_bg, cfg_fg, True, "center", "64748B" if cfg else "CBD5E1", 0.45),
                ("", "FFFFFF", "0F172A", False, "center", "475569", 0.65),
                ("", "FFFFFF", "0F172A", False, "center", "475569", 0.65),
            ]
            px = MARGIN_X
            for (_, p_w, _), (c_txt, c_bg, c_fg, c_bold, c_align, b_hex, b_w) in zip(pallet_cols, row_cells):
                pdf.rect(px, y, p_w, pallet_row_h, fill_hex=c_bg, stroke_hex=b_hex, line_w=b_w)
                if c_txt:
                    pdf.text(
                        px + 5.0,
                        y + 13.8,
                        c_txt,
                        size=8.2,
                        bold=c_bold,
                        color_hex=c_fg,
                        align=c_align,
                        box_w=p_w - 10.0,
                    )
                px += p_w
            y += pallet_row_h

        # Extra aftekenstrook onderaan de Chauffeurslijst (nooit loze tabelkop erboven!)
        if role_key == "chauffeur":
            sign_h = 26.0
            if y + sign_h + 6 > MAX_Y:
                y = start_section_page(include_table_header=False)
            y += 6.0
            pdf.rect(MARGIN_X, y, CONTENT_W, sign_h, fill_hex="F8FAFC", stroke_hex="94A3B8", line_w=0.6)
            pdf.text(MARGIN_X + 10, y + 16.5, "Chauffeur: ________________________________", size=8.2, bold=True, color_hex="334155")
            pdf.text(MARGIN_X + 275, y + 16.5, "Datum: ____ / ____ / 20____", size=8.2, bold=True, color_hex="334155")
            pdf.text(MARGIN_X + 470, y + 16.5, "Handtekening klant: ________________________________", size=8.2, bold=True, color_hex="334155")

    for r_key in roles:
        render_section(r_key)

    # Voetnoot op elke pagina met globaal paginanummer
    total_pages = len(pdf.pages)
    for p_idx, (r_title, r_badge, _) in enumerate(page_meta):
        pdf._cur = pdf.pages[p_idx]
        fy = _PdfCanvas.PAGE_H - 18.0
        pdf.line(MARGIN_X, fy - 10, MARGIN_X + CONTENT_W, fy - 10, stroke_hex="CBD5E1", line_w=0.5)
        pdf.text(
            MARGIN_X,
            fy,
            f"Vandermaesen NV  |  {r_title} ({r_badge})  |  {klant_label}",
            size=7.8,
            color_hex="64748B",
        )
        pdf.text(
            MARGIN_X + CONTENT_W - 140,
            fy,
            f"Pagina {p_idx + 1} van {total_pages}",
            size=7.8,
            bold=True,
            color_hex="334155",
            align="right",
            box_w=140,
        )

    pdf.write_pdf(out_path)
    return out_path
