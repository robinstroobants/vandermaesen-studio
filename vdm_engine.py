#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
VDM Prijslijst Studio — Lokale Engine, Markdown Mailer & Sanitizer (v1.2.0)
100% Offline, Pure Python Stdlib (Geen externe libraries nodig).
Ontwikkeld voor Vandermaesen NV (Nick Cuppers) door Webbit / Robin Stroobants.
"""

import os
import re
import io
import csv
import json
import email
import ssl
import time
import urllib.error
import urllib.request
from email import policy
from email.message import EmailMessage
from email.utils import formataddr, formatdate
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta

APP_VERSION = "1.4.0"
# Zodra je de GitHub repo aanmaakt, vul je hier de raw base URL in voor 1-klik updates bij Nick:
GITHUB_RAW_BASE_URL = os.environ.get(
    "VDM_UPDATE_URL",
    "https://raw.githubusercontent.com/robinstroobants/vandermaesen-studio/main"
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIDENTIAL_DIR = os.path.join(BASE_DIR, "confidential")
RAW_DIR = CONFIDENTIAL_DIR
DATA_DIR = os.path.join(CONFIDENTIAL_DIR, "data")
OUT_DIR = os.path.join(CONFIDENTIAL_DIR, "output")
ASSETS_DIR = os.path.join(BASE_DIR, "assets")
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates", "mails")

LOGO_PATH = os.path.join(ASSETS_DIR, "vdm_logo.png")
BRON_NL_PATH = os.path.join(CONFIDENTIAL_DIR, "Art. Prijzen_BRON_20260601.xlsx")
VOORWAARDEN_PATH = os.path.join(CONFIDENTIAL_DIR, "Overzicht speciale voorwaarden klanten 121125.xlsx")
CONFIG_JSON_PATH = os.path.join(DATA_DIR, "klanten_config.json")
SETTINGS_JSON_PATH = os.path.join(DATA_DIR, "campagne_settings.json")
MASTER_EXCEL_PATH = os.path.join(CONFIDENTIAL_DIR, "00_MASTER_KLANTENCONFIG.xlsx")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
ET.register_namespace("x15", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main")
ET.register_namespace("x16r2", "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main")
ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
ET.register_namespace("xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
ET.register_namespace("xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")
ET.register_namespace("xr6", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6")
ET.register_namespace("xr10", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10")
ET.register_namespace("xcalcf", "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures")


def serialize_ooxml_part(root, default_ns=None):
    """Serialize an OOXML ElementTree part cleanly and ensure mc:Ignorable only lists declared prefixes."""
    raw = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    text = raw.decode("utf-8")
    if default_ns is not None and f'xmlns:ns0="{default_ns}"' in text:
        text = text.replace(f'xmlns:ns0="{default_ns}"', f'xmlns="{default_ns}"')
        text = text.replace("<ns0:", "<").replace("</ns0:", "</")
    m_open = re.search(r"<[A-Za-z_][^>]*>", text[text.find("?>") + 2:] if "?>" in text else text)
    if m_open and "mc:Ignorable=" in m_open.group(0):
        offset = (text.find("?>") + 2) if "?>" in text else 0
        tag_start = offset + m_open.start()
        tag_end = offset + m_open.end()
        open_tag = text[tag_start:tag_end]
        declared = set(re.findall(r'xmlns:([A-Za-z0-9_.-]+)=', open_tag))
        def _fix_ignorable(match):
            prefixes = [p for p in match.group(1).split() if p in declared]
            return f' mc:Ignorable="{" ".join(prefixes)}"' if prefixes else ""
        fixed_tag = re.sub(r'\s+mc:Ignorable="([^"]*)"', _fix_ignorable, open_tag)
        text = text[:tag_start] + fixed_tag + text[tag_end:]
    return text.encode("utf-8")

NL_MAANDEN = [
    "", "januari", "februari", "maart", "april", "mei", "juni",
    "juli", "augustus", "september", "oktober", "november", "december"
]
FR_MAANDEN = [
    "", "janvier", "février", "mars", "avril", "mai", "juin",
    "juillet", "août", "septembre", "octobre", "novembre", "décembre"
]

STANDARD_TABS_META = [
    ("RP", "Ronde palen (RP)"),
    ("RP V 2", "Ronde palen verpakt per 2 (RP V 2)"),
    ("RP V 30", "Ronde palen verpakt per 30 (RP V 30)"),
    ("SP", "Steunpalen (SP)"),
    ("TOEBEH", "Toebehoren (TOEBEH)"),
    ("DS 2D", "Dubbel staalmatten 2D (DS 2D)"),
    ("PREST 3D", "Prestipli staalmatten 3D (PREST 3D)"),
    ("VPI", "Vierkante palen met inserts (VPI)"),
    ("VPZ", "Vierkante palen (VPZ)"),
    ("VPUS", "Vierkante palen met smalle U (VPUS)"),
    ("VPUB", "Vierkante palen met brede U (VPUB)"),
    ("VP + VOET", "Palen op voetplaat + losse voeten (VP+VOET)"),
    ("SKP", "Steenkorfpalen (SKP)"),
    ("VDM GP", "VDM gleufpalen (VDM GP)"),
    ("VLP GP", "VLP gleufpalen (VLP GP)"),
    ("MEHA GP", "MEHA gleufpalen (MEHA GP)"),
    ("VDM BAND", "VDM band (VDM BAND)"),
    ("BPH", "Betonplaathouders (BPH)"),
    ("EP", "Enkele tuinpoorten (EP)"),
    ("DP", "Dubbele tuinpoorten (DP)"),
    ("EPDS", "Enkele poorten met dubbel staalmatvulling (EPDS)"),
    ("DPDS", "Dubbele poorten met dubbel staalmatvulling (DPDS)"),
    ("MAATP", "Toeslag maatpoorten (MAATP)"),
    ("MAGNELUS", "Magnelus poorten (MAGNELUS)"),
]

OPTIONAL_TABS_META = [
    ("PK", "Poortkaders (PK)"),
    ("PK DS", "Poortkaders dubbel staalmat (PK DS)"),
    ("PP SETS", "Sets poortpalen (PP SETS)"),
    ("SLOTEN", "Sloten (SLOTEN)"),
    ("RP SCHETS", "Ronde palen met schetsplaat (RP SCHETS)"),
    ("RP PRES", "Ronde palen met geperst uiteinde (RP PRES)"),
    ("VPB", "Vierkante palen met boringen (VPB)"),
    ("RP VP 1", "Ronde palen verpakt per stuk (RP VP 1)"),
]

# Exacte 32 tabblad-kolommen (C..AH) uit Nicks nieuwe 5-tab Master Klantenconfiguratie
MASTER_5TAB_TAB_COLUMNS = [
    ("RP", "Ronde palen (RP) tabblad zichtbaar"),
    ("RP V 2", "Ronde palen verpakt per 2 (RP V 2) tabblad zichtbaar"),
    ("RP V 30", "Ronde palen verpakt per 30 (RP V 30) tabblad zichtbaar"),
    ("SP", "Steunpalen (SP) tabblad zichtbaar"),
    ("TOEBEH", "Toebehoren (TOEBEH) tabblad zichtbaar"),
    ("DS 2D", "Dubbel staalmatten 2D (DS 2D) tabblad zichtbaar"),
    ("PREST 3D", "Prestipli staalmatten 3D (PREST 3D) tabblad zichtbaar"),
    ("VPI", "Vierkante palen met inserts (VPI) tabblad zichtbaar"),
    ("VPZ", "Vierkante palen (VPZ) tabblad zichtbaar"),
    ("VPUS", "Vierkante palen met smalle U (VPUS) tabblad zichtbaar"),
    ("VPUB", "Vierkante palen met brede U (VPUB) tabblad zichtbaar"),
    ("VP + VOET", "Palen op voetplaat + losse voeten (VP+VOET) tabblad zichtbaar"),
    ("SKP", "Steenkorfpalen (SKP) tabblad zichtbaar"),
    ("VDM GP", "VDM gleufpalen (VDM GP) tabblad zichtbaar"),
    ("VLP GP", "VLP gleufpalen (VLP GP) tabblad zichtbaar"),
    ("MEHA GP", "MEHA gleufpalen (MEHA GP) tabblad zichtbaar"),
    ("VDM BAND", "VDM band (VDM BAND) tabblad zichtbaar"),
    ("BPH", "Betonplaathouders (BPH) tabblad zichtbaar"),
    ("EP", "Enkele tuinpoorten (EP) tabblad zichtbaar"),
    ("DP", "Dubbele tuinpoorten (DP) tabblad zichtbaar"),
    ("EPDS", "Enkele poorten met dubbel staalmatvulling (EPDS) tabblad zichtbaar"),
    ("DPDS", "Dubbele poorten met dubbel staalmatvulling (DPDS) tabblad zichtbaar"),
    ("MAATP", "Toeslag maatpoorten (MAATP) tabblad zichtbaar"),
    ("MAGNELUS", "Magnelus poorten (MAGNELUS) tabblad zichtbaar"),
    ("PK", "PK tabblad zichtbaar"),
    ("PK DS", "PK DS tabblad zichtbaar"),
    ("PP SETS", "PP SETS tabblad zichtbaar"),
    ("SLOTEN", "SLOTEN tabblad zichtbaar"),
    ("RP SCHETS", "RP SCHETS tabblad zichtbaar"),
    ("RP PRES", "RP PRES tabblad zichtbaar"),
    ("VPB", "VPB tabblad zichtbaar"),
    ("RP VP 1", "RP VP 1 tabblad zichtbaar"),
]

ALL_TAB_LABELS = dict(STANDARD_TABS_META + OPTIONAL_TABS_META)
ALL_TAB_LABELS.setdefault("RP VERPAKT", "Ronde palen verpakt (RP VERPAKT)")

KNOWN_FRENCH_CLIENTS = {
    "ARDENNES CLOTURES",
    "CLÔTURES OLIVIER",
    "CLOTURES OLIVIER",
    "CODEN TRADE SPRL",
    "EASYFENCE SRL",
    "ESPACE CHASSART",
    "EURO-FENCING",
    "LEBOUTTE & CIE SPRL",
    "BOLOGNE",
    "BOLOGNE SRL",
}

REVERSED_CONTACT_FIRSTNAMES = {
    "LUX DANI": "Dani",
    "SMEKENS GLENN": "Glenn",
}

_VERPAKT_STRIP_COLS = {"L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z"}

INTERNAL_COLS_TO_STRIP = {
    "RP": {"K", "L", "M"},
    "RP V 2": set(_VERPAKT_STRIP_COLS),
    "RP V 30": set(_VERPAKT_STRIP_COLS),
    "RP VP 1": set(_VERPAKT_STRIP_COLS),
    "DS 2D": {"H", "I", "J", "K", "L"},
    "PREST 3D": {"H", "I", "J", "K", "L", "M", "N", "O", "P", "Q"},
    "VPI": {"H", "I", "J", "K", "L"},
    "VPZ": {"H", "I", "J"},
    "VPUS": {"K", "L", "M"},
    "VPUB": {"H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T"},
    "SKP": {"H", "I", "J", "K", "L"},
    "MEHA GP": {"J", "K", "L", "M", "N"},
    "EP": {"K", "L"},
    "DP": {"K", "L"},
    "EPDS": {"I", "J", "K"},
    "DPDS": {"I", "J", "K"},
    "MAATP": {"F", "G", "H", "I", "J", "K"},
    "MAGNELUS": {"I", "J", "K"},
    "PK": {"L", "M", "N", "O", "P", "Q", "R", "S", "T"},
    "PK DS": {"L", "M", "N", "O", "P", "Q", "R", "S"},
    "RP SCHETS": {"H", "I", "J", "K", "L", "M", "N", "O"},
    "RP PRES": {"H", "I", "J", "K", "L", "M", "N", "O", "P"},
    "VPB": {"H", "I", "J", "K", "L", "M", "N"},
    "RP VERPAKT": {"J", "K", "L", "M", "N", "O", "P"},
}


# ==============================================================================
# CAMPAGNE INSTELLINGEN & VARIABELE DATUMS
# ==============================================================================

DEFAULT_SETTINGS = {
    "ingangsdatum_iso": "2026-06-01",
    "bron_nl": "Art. Prijzen_BRON_20260601.xlsx",
    "bron_fr": "Art. Prijzen_BRON_20260601.xlsx",
    "template_nl": "prijsstijging_algemeen_nl.md",
    "template_fr": "prijsstijging_algemeen_fr.md",
    "pas_begindatum_aan_in_excel": False,
    "mail_logo_file": "",
    "mail_logo_width": 215,
}


def load_campaign_settings():
    os.makedirs(DATA_DIR, exist_ok=True)
    if not os.path.exists(SETTINGS_JSON_PATH):
        save_campaign_settings(DEFAULT_SETTINGS)
        return dict(DEFAULT_SETTINGS)
    try:
        with open(SETTINGS_JSON_PATH, "r", encoding="utf-8") as f:
            data = json.load(f)
        merged = dict(DEFAULT_SETTINGS)
        merged.update(data)
        return merged
    except Exception:
        return dict(DEFAULT_SETTINGS)


def save_campaign_settings(settings):
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(SETTINGS_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(settings, f, indent=2, ensure_ascii=False)


def get_date_variables(ingangsdatum_iso="2026-06-01"):
    """Berekent alle datum-formaten (kort, lang NL, lang FR, bestandsnaam-code, Excel serial) vanuit YYYY-MM-DD."""
    try:
        dt = datetime.strptime(ingangsdatum_iso, "%Y-%m-%d")
    except ValueError:
        dt = datetime(2026, 6, 1)
    datum_code = dt.strftime("%Y%m%d")
    datum_kort = f"{dt.day}/{dt.month}/{str(dt.year)[2:]}"
    datum_volledig = dt.strftime("%d/%m/%Y")
    datum_lang_nl = f"{dt.day} {NL_MAANDEN[dt.month]} {dt.year}"
    datum_lang_fr = f"{'1er' if dt.day == 1 else dt.day} {FR_MAANDEN[dt.month]} {dt.year}"
    excel_serial = (dt - datetime(1899, 12, 30)).days
    return {
        "ingangsdatum_iso": dt.strftime("%Y-%m-%d"),
        "datum_code": datum_code,
        "ingangsdatum_kort": datum_kort,
        "ingangsdatum_ddmmyyyy": datum_volledig,
        "ingangsdatum_lang_nl": datum_lang_nl,
        "ingangsdatum_lang_fr": datum_lang_fr,
        "excel_serial": excel_serial,
    }


def parse_email_list(raw_email):
    """Splitst één of meerdere e-mailadressen (gescheiden door ';' of ',') in een zuivere lijst."""
    if not raw_email:
        return []
    out = []
    for part in re.split(r"[;,]+", str(raw_email)):
        addr = part.strip()
        if addr and "@" in addr and addr not in out:
            out.append(addr)
    return out


def split_contact_persons(raw_contact):
    """Splitst meerdere contactpersonen op ';', ',', '&', '/', ' en ' of ' et '."""
    if not raw_contact:
        return []
    return [
        p.strip()
        for p in re.split(r"[;,&/]|\s+en\s+|\s+et\s+", str(raw_contact), flags=re.IGNORECASE)
        if p and p.strip()
    ]


def extract_contact_first_name(person_name, raw_email=""):
    """
    Haalt de voornaam uit een volledige naam (bv. 'Kamiel Vandendriessche' -> 'Kamiel',
    'Marie-Noëlle Collet' -> 'Marie-Noëlle') en herkent omgekeerde notaties zoals
    'Smekens Glenn' (via glenn@dfence.be of override) en 'Lux Dani' -> 'Dani'.
    """
    clean = re.sub(r"\s+", " ", str(person_name or "").strip())
    if not clean:
        return ""
    up = clean.upper()
    if up in REVERSED_CONTACT_FIRSTNAMES:
        return REVERSED_CONTACT_FIRSTNAMES[up]
    tokens = clean.split(" ")
    if len(tokens) == 1:
        return tokens[0]
    if len(tokens) == 2 and raw_email:
        t0 = re.sub(r"[^a-z0-9]", "", tokens[0].lower())
        t1 = re.sub(r"[^a-z0-9]", "", tokens[1].lower())
        locals_clean = [
            re.sub(r"[^a-z0-9]", "", addr.split("@", 1)[0].lower())
            for addr in parse_email_list(raw_email)
        ]
        if len(t1) >= 3 and any(lp.startswith(t1) for lp in locals_clean) and not any(lp.startswith(t0) for lp in locals_clean):
            return tokens[1]
    return tokens[0]


def format_smart_greeting(customer):
    """
    Zorgt dat elke mail een persoonlijke aanspreking heeft:
    1. Als er een specifieke aanspreking is ingevuld (bv. 'Goedemiddag Anja,\\nGoedemiddag Mario,'), gebruik die
       (tenzij daar nog ruwe ';' of ongesplitste achternamen in zaten).
    2. Als er één of meerdere contactpersonen zijn ingevuld (bv. 'Mario De Peet ; Anja Van Laer'),
       gebruik de voornamen: 'Goedemiddag Mario,\\nGoedemiddag Anja,' / 'Bonjour Cédric,'.
    3. Anders: gebruik een nette bedrijfsaanspreking 'Beste team van [Klantnaam],' (nooit een kale 'Beste,').
    """
    lang = customer.get("taal", "NL")
    custom_aanspr = str(customer.get("aanspreking", "")).strip()
    contact = str(customer.get("contactpersoon", "")).strip()
    raw_email = str(customer.get("email", "")).strip()
    klantnaam = (
        customer.get("klantnaam", "")
        .replace(" (SPECIALS)", "")
        .replace(" (STANDAARD_ROOD)", "")
        .replace(" (CATEGORIE_BLAUW)", "")
        .replace(" (INACTIEF)", "")
        .replace(" (SPORADISCH)", "")
    )

    if custom_aanspr and custom_aanspr.lower() not in ("beste,", "bonjour,", "beste", "bonjour") and ";" not in custom_aanspr:
        return custom_aanspr
    if contact:
        persons = split_contact_persons(contact)
        first_names = [extract_contact_first_name(p, raw_email) for p in persons]
        first_names = [fn for fn in first_names if fn]
        if first_names:
            prefix = "Bonjour" if lang == "FR" else "Goedemiddag"
            return "\n".join(f"{prefix} {fn}," for fn in first_names)

    if lang == "FR":
        return f"Bonjour l'équipe de {klantnaam},"
    return f"Beste team van {klantnaam},"


# ==============================================================================
# MARKDOWN TEMPLATES BEHEER & PARSER
# ==============================================================================

def list_mail_templates():
    """Geeft alle beschikbare Markdown mailtemplates uit templates/mails/ terug."""
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    templates = []
    for fn in sorted(os.listdir(TEMPLATES_DIR)):
        if not fn.endswith(".md"):
            continue
        p = os.path.join(TEMPLATES_DIR, fn)
        with open(p, "r", encoding="utf-8") as f:
            raw = f.read()
        meta, body = parse_markdown_template(raw)
        templates.append({
            "filename": fn,
            "naam": meta.get("naam", fn),
            "taal": meta.get("taal", "NL"),
            "onderwerp": meta.get("onderwerp", "Prijslijst {{ingangsdatum_kort}}"),
            "body": body,
            "raw": raw,
        })
    return templates


def parse_markdown_template(raw_text):
    """Splitst YAML-achtige frontmatter (--- ... ---) en de Markdown body."""
    meta = {}
    body = raw_text
    m = re.match(r"^---\s*\r?\n(.*?)\r?\n---\s*\r?\n(.*)$", raw_text, re.DOTALL)
    if m:
        fm_lines = m.group(1).splitlines()
        body = m.group(2).strip()
        for line in fm_lines:
            if ":" in line:
                k, v = line.split(":", 1)
                meta[k.strip().lower()] = v.strip()
    return meta, body


def save_mail_template(filename, naam, taal, onderwerp, body):
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    filename = (filename or "").strip()
    if not filename:
        # Genereer automatisch een nette bestandsnaam op basis van de templatenaam en taal
        slug = re.sub(r"[^a-z0-9]+", "_", naam.lower()).strip("_") or "template"
        filename = f"{slug}_{taal.lower()}.md"
    if not filename.endswith(".md"):
        filename += ".md"
    safe_fn = re.sub(r"[^a-zA-Z0-9_.-]", "_", filename)
    content = f"---\nnaam: {naam}\ntaal: {taal}\nonderwerp: {onderwerp}\n---\n{body.strip()}\n"
    path = os.path.join(TEMPLATES_DIR, safe_fn)
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)
    return safe_fn


def markdown_to_html_and_text(md_text, lang="NL", cid_logo="vdm_logo_001", logo_width=215):
    """Converteert een ingevulde Markdown mailtemplate naar nette HTML (incl. VDM handtekening) en Plain Text."""
    try:
        w = max(60, min(800, int(logo_width)))
    except Exception:
        w = 215
    img_tag = f'<img src="cid:{cid_logo}" alt="Vandermaesen" width="{w}" style="max-width:100%;height:auto;">'

    if lang == "FR":
        sig_html = f"""<p style="color:#595959;">Cordialement,</p>
<p><strong>Nick Cuppers</strong><br>
Téléphone: +32 13 66 20 79<br>
Email: <a href="mailto:nick@vandermaesen-nv.com">nick@vandermaesen-nv.com</a><br>
<a href="https://vandermaesenafsluitingen.be/">https://vandermaesenafsluitingen.be/</a><br>
Hulsterweg 19 – BE 3980 Tessenderlo – Ham</p>
<p>{img_tag}</p>"""
        sig_txt = (
            "Cordialement,\n\nNick Cuppers\nTéléphone: +32 13 66 20 79\n"
            "Email: nick@vandermaesen-nv.com\nhttps://vandermaesenafsluitingen.be/\n"
            "Hulsterweg 19 – BE 3980 Tessenderlo – Ham"
        )
    else:
        sig_html = f"""<p style="color:#595959;">Vriendelijke groeten,</p>
<p><strong>Nick Cuppers</strong><br>
Telefoon: +32 13 66 20 79<br>
Email: <a href="mailto:nick@vandermaesen-nv.com">nick@vandermaesen-nv.com</a><br>
<a href="https://vandermaesenafsluitingen.be/">https://vandermaesenafsluitingen.be/</a><br>
Hulsterweg 19 – BE 3980 Tessenderlo – Ham</p>
<p style="font-size:9.5pt;color:#333;"><strong>Wil u snel onze offerte ontvangen? Klik dan op onderstaande knop, vervolledig de stappen en u ontvangt spoedig onze aanbieding.</strong></p>
<p><a href="https://vandermaesenafsluitingen.be/" style="display:inline-block;background:#0078d4;color:#ffffff;text-decoration:none;padding:6px 16px;border-radius:999px;font-weight:bold;font-size:10pt;">Vraag een offerte aan</a></p>
<p>{img_tag}</p>"""
        sig_txt = (
            "Vriendelijke groeten,\n\nNick Cuppers\nTelefoon: +32 13 66 20 79\n"
            "Email: nick@vandermaesen-nv.com\nhttps://vandermaesenafsluitingen.be/\n"
            "Hulsterweg 19 – BE 3980 Tessenderlo – Ham"
        )

    plain_text = md_text.replace("{{handtekening}}", sig_txt).replace("{{afbeelding}}", "")
    plain_text = re.sub(r"\*\*(.*?)\*\*", r"\1", plain_text)
    plain_text = re.sub(r"`(.*?)`", r"\1", plain_text)

    # Bouw HTML blok per blok op
    blocks = re.split(r"\r?\n\r?\n+", md_text.strip())
    html_parts = []
    for block in blocks:
        b_strip = block.strip()
        if not b_strip:
            continue
        if b_strip == "{{handtekening}}":
            html_parts.append(sig_html)
            continue
        if b_strip == "{{afbeelding}}":
            html_parts.append(f"<p>{img_tag}</p>")
            continue

        lines = b_strip.splitlines()
        if all(l.strip().startswith("- ") or l.strip().startswith("* ") for l in lines):
            li_items = []
            for l in lines:
                item_txt = l.strip()[2:]
                item_txt = _inline_md_to_html(item_txt)
                li_items.append(f"  <li>{item_txt}</li>")
            html_parts.append("<ul>\n" + "\n".join(li_items) + "\n</ul>")
        else:
            p_html = "<br>\n".join(_inline_md_to_html(l) for l in lines)
            html_parts.append(f"<p>{p_html}</p>")

    full_html = (
        '<html><body style="font-family: Calibri, Arial, sans-serif; font-size: 11pt; color: #000000; line-height: 1.45;">\n'
        + "\n".join(html_parts)
        + "\n</body></html>"
    )
    return full_html, plain_text


def _inline_md_to_html(text):
    text = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    text = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", text)
    text = re.sub(r"\*(.+?)\*", r"<em>\1</em>", text)
    text = re.sub(r"`(.+?)`", r'<code style="background:#f1f5f9;padding:1px 4px;border-radius:3px;">\1</code>', text)
    text = re.sub(r"\[(.+?)\]\((.+?)\)", r'<a href="\2">\1</a>', text)
    return text


def render_customer_mail_content(customer, xlsx_filename, settings=None, template_override=None, logo_width_override=None):
    """Vult alle variabelen ({{aanspreking}}, {{ingangsdatum_lang}}, {{klantnaam}}, etc.) in voor een klant."""
    if settings is None:
        settings = load_campaign_settings()
    dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))
    lang = customer.get("taal", "NL")

    if template_override:
        meta, body = parse_markdown_template(template_override)
    else:
        tpl_fn = settings.get("template_fr" if lang == "FR" else "template_nl", "")
        tpl_path = os.path.join(TEMPLATES_DIR, tpl_fn)
        if not os.path.exists(tpl_path):
            tpl_path = os.path.join(
                TEMPLATES_DIR,
                "prijsstijging_algemeen_fr.md" if lang == "FR" else "prijsstijging_algemeen_nl.md"
            )
        with open(tpl_path, "r", encoding="utf-8") as f:
            meta, body = parse_markdown_template(f.read())

    clean_klantnaam = customer["klantnaam"].replace(" (SPECIALS)", "").replace(" (STANDAARD_ROOD)", "")
    aanspreking = format_smart_greeting(customer)
    ingangsdatum_lang = dvars["ingangsdatum_lang_fr"] if lang == "FR" else dvars["ingangsdatum_lang_nl"]

    replacements = {
        "{{aanspreking}}": aanspreking,
        "{{contactpersoon}}": customer.get("contactpersoon") or clean_klantnaam,
        "{{klantnaam}}": clean_klantnaam,
        "{{klantnr}}": customer.get("klantnr") or "",
        "{{ingangsdatum_lang}}": ingangsdatum_lang,
        "{{ingangsdatum_kort}}": dvars["ingangsdatum_kort"],
        "{{ingangsdatum_ddmmyyyy}}": dvars["ingangsdatum_ddmmyyyy"],
        "{{datum_code}}": dvars["datum_code"],
        "{{bijlage_naam}}": xlsx_filename,
    }

    subj = meta.get("onderwerp", "Prijsstijging {{ingangsdatum_kort}}")
    filled_body = body
    for k, v in replacements.items():
        subj = subj.replace(k, str(v))
        filled_body = filled_body.replace(k, str(v))

    logo_w = logo_width_override if logo_width_override is not None else settings.get("mail_logo_width", 215)
    html_body, plain_body = markdown_to_html_and_text(filled_body, lang=lang, logo_width=logo_w)
    return subj, html_body, plain_body


# ==============================================================================
# EXCEL HULPFUNCTIES & PARSERS
# ==============================================================================

def split_cell_ref(ref):
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    if not m:
        return "", 0
    return m.group(1), int(m.group(2))


def col_to_idx(col_str):
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def idx_to_col(idx):
    res = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res.append(chr(ord("A") + rem))
    return "".join(reversed(res))


def excel_serial_to_date_str(val):
    try:
        serial = int(float(val))
        if 40000 <= serial <= 60000:
            dt = datetime(1899, 12, 30) + timedelta(days=serial)
            return dt.strftime("%d/%m/%Y")
    except Exception:
        pass
    return str(val)


def parse_rp_discount(raw_val):
    if raw_val is None or str(raw_val).strip() == "":
        return 0.0, ""
    s = str(raw_val).strip()
    m = re.search(r"([+-]?\d+(?:[.,]\d+)?)\s*%", s)
    if m:
        val = float(m.group(1).replace(",", ".")) / 100.0
        return round(val, 6), s
    try:
        num = float(s.replace(",", "."))
        if abs(num) < 0.5 and num != 0:
            return round(num, 6), f"{num*100:.2f}% (Blauwe lijst)"
        return round(num / 100.0, 6), ""
    except ValueError:
        return 0.0, s


def parse_band_discount(raw_val):
    if raw_val is None or str(raw_val).strip() == "":
        return {"stuk_pct": 0.0, "pallet_pct": 0.05, "op_aanvraag": False, "raw": ""}
    s = str(raw_val).strip()
    if "aanvr" in s.lower():
        return {"stuk_pct": 0.0, "pallet_pct": 0.0, "op_aanvraag": True, "raw": s}
    m_both = re.search(r"\(1\)\s*(\d+(?:[.,]\d+)?)\s*-\s*\(VP\)\s*(\d+(?:[.,]\d+)?)", s, re.I)
    if m_both:
        return {
            "stuk_pct": round(float(m_both.group(1).replace(",", ".")) / 100.0, 6),
            "pallet_pct": round(float(m_both.group(2).replace(",", ".")) / 100.0, 6),
            "op_aanvraag": False,
            "raw": s,
        }
    m_vp = re.search(r"\(VP\)\s*(\d+(?:[.,]\d+)?)", s, re.I)
    if m_vp:
        return {
            "stuk_pct": 0.0,
            "pallet_pct": round(float(m_vp.group(1).replace(",", ".")) / 100.0, 6),
            "op_aanvraag": False,
            "raw": s,
        }
    try:
        v = float(s.replace(",", "."))
        pct = v / 100.0 if v >= 1 else v
        return {"stuk_pct": 0.0, "pallet_pct": round(pct, 6), "op_aanvraag": False, "raw": s}
    except ValueError:
        return {"stuk_pct": 0.0, "pallet_pct": 0.05, "op_aanvraag": False, "raw": s}


def parse_ep_dp_discount(raw_val):
    if raw_val is None or str(raw_val).strip() == "":
        return 0.0, 0.0, ""
    s = str(raw_val).strip()
    m = re.search(r"\(1\)\s*(\d+(?:[.,]\d+)?)\s*-\s*\(10\)\s*(\d+(?:[.,]\d+)?)", s)
    if m:
        d1 = round(float(m.group(1).replace(",", ".")) / 100.0, 6)
        d10 = round(float(m.group(2).replace(",", ".")) / 100.0, 6)
        return d1, d10, s
    m_single = re.search(r"(\d+(?:[.,]\d+)?)", s)
    if m_single:
        d = round(float(m_single.group(1).replace(",", ".")) / 100.0, 6)
        return d, d, s
    return 0.0, 0.0, s


def determine_tabs_for_customer(row_dict, group_name):
    q_note = str(row_dict.get("Q", "")).strip()
    q_upper = q_note.upper()

    if group_name == "SPECIALS" and q_note:
        if "ENKEL POORTKADERS + VDM-BAND" in q_upper:
            return ["VDM BAND", "PK", "PK DS"]
        if "ENKEL POORTEN + VDM-BAND" in q_upper:
            return ["VDM BAND", "EP", "DP", "EPDS", "DPDS", "MAATP"]
        if "ENKEL POORTEN" in q_upper:
            tabs = ["EP", "DP", "EPDS", "DPDS", "MAATP"]
            if str(row_dict.get("N", "")).strip().upper() == "X":
                tabs += ["PK", "PK DS", "PP SETS", "SLOTEN"]
            return tabs
        if "STEENKORFPALEN" in q_upper:
            return ["SKP"]
        if "TOEBEHOREN, GP, BAND, POORTEN" in q_upper:
            return ["TOEBEH", "VDM GP", "VLP GP", "MEHA GP", "VDM BAND", "EP", "DP", "EPDS", "DPDS", "MAATP"]
        if q_upper == "VPZ, GP, BAND":
            return ["VPZ", "VDM GP", "VLP GP", "MEHA GP", "VDM BAND"]
        if "VPI, VPZ, VPUS, VPUB" in q_upper:
            return ["VPI", "VPZ", "VPUS", "VPUB", "VP + VOET", "SKP", "VDM GP", "VLP GP", "MEHA GP"]
        if "GP, VPUB, BAND" in q_upper:
            return ["VPUB", "VDM GP", "VLP GP", "MEHA GP", "VDM BAND"]

    tabs = [t[0] for t in STANDARD_TABS_META]
    if "PRESTIPLI NETTEN NVT" in q_upper:
        tabs = [t for t in tabs if t not in ("DS 2D", "PREST 3D")]

    if str(row_dict.get("N", "")).strip().upper() == "X":
        tabs.extend(["PK", "PK DS", "PP SETS", "SLOTEN"])
    if str(row_dict.get("I", "")).strip().upper() == "X":
        tabs.append("RP SCHETS")
    if str(row_dict.get("D", "")).strip().upper() == "X":
        tabs.append("RP PRES")
    if str(row_dict.get("H", "")).strip().upper() == "X":
        tabs.append("VPB")
    if str(row_dict.get("E", "")).strip().upper() == "X":
        tabs.append("RP VERPAKT")

    return tabs


def parse_voorwaarden_excel(xlsx_path=VOORWAARDEN_PATH):
    ns = {"main": NS_MAIN}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(".//main:si", ns):
                ss.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))

        # Detecteer oranje gearceerde cellen (theme="5") = Franstalige klanten
        orange_xf_indices = set()
        if "xl/styles.xml" in z.namelist():
            st_xml = ET.fromstring(z.read("xl/styles.xml"))
            fills = []
            for fill in st_xml.findall(".//main:fills/main:fill", ns):
                pf = fill.find("main:patternFill", ns)
                fg = pf.find("main:fgColor", ns) if pf is not None else None
                fills.append(fg.attrib if fg is not None else {})
            for idx_xf, xf in enumerate(st_xml.findall(".//main:cellXfs/main:xf", ns)):
                fid = int(xf.attrib.get("fillId", 0))
                if 0 <= fid < len(fills) and fills[fid].get("theme") == "5":
                    orange_xf_indices.add(idx_xf)

        sh_xml = ET.fromstring(z.read("xl/worksheets/sheet1.xml"))

        customers = []
        current_group = "STANDAARD_ROOD"

        for r in sh_xml.findall(".//main:row", ns):
            if str(r.attrib.get("hidden", "")).strip().lower() in ("1", "true"):
                continue
            r_idx = int(r.attrib.get("r"))
            if r_idx <= 3:
                continue
            row_dict = {}
            is_orange_fr = False
            for c in r.findall("main:c", ns):
                ref = c.attrib.get("r")
                col, _ = split_cell_ref(ref)
                if col in ("A", "B"):
                    s_attr = c.attrib.get("s")
                    if s_attr and s_attr.isdigit() and int(s_attr) in orange_xf_indices:
                        is_orange_fr = True
                ctype = c.attrib.get("t")
                v_el = c.find("main:v", ns)
                val = v_el.text if v_el is not None else ""
                if ctype == "s" and val.isdigit():
                    val = ss[int(val)]
                if val is not None and str(val).strip() != "":
                    row_dict[col] = str(val).strip()

            b_val = row_dict.get("B", "")
            if not b_val:
                continue

            if "OUDE CATEGORIE BLAUW" in b_val.upper():
                current_group = "CATEGORIE_BLAUW"
                continue
            elif b_val.upper() == "SPECIALS":
                current_group = "SPECIALS"
                continue
            elif "LANGE TIJD INACTIEF" in b_val.upper():
                current_group = "INACTIEF"
                continue
            elif "SPORADISCH AFHALEN" in b_val.upper():
                current_group = "SPORADISCH"
                continue
            elif "NIET MEER ACTIEF" in b_val.upper():
                current_group = "STOPGEZET"
                continue

            klantnr = row_dict.get("A", "")
            klantnaam = b_val.strip()
            if any(c["klantnaam"] == klantnaam for c in customers):
                klantnaam = f"{klantnaam} ({current_group})"

            rp_disc, rp_note = parse_rp_discount(row_dict.get("C"))
            band_info = parse_band_discount(row_dict.get("L"))
            ep_1, ep_10, _ = parse_ep_dp_discount(row_dict.get("O"))

            bph_raw = row_dict.get("M", "")
            bph_pct = 0.05 if "5" in bph_raw else 0.0

            op_raw = row_dict.get("P", "5")
            try:
                op_pct = float(op_raw.replace(",", ".")) / 100.0
            except ValueError:
                op_pct = 0.05

            q_note = row_dict.get("Q", "")
            geen_meerkost_7016 = "GEEN MEERKOST VOOR RAL 7016" in q_note.upper()

            meha_mode = "STANDAARD"
            if str(row_dict.get("K", "")).strip().upper() == "X":
                if "LENAERS" in klantnaam.upper():
                    meha_mode = "LENAERS"
                elif "DE PRIL" in klantnaam.upper() or "LM" in klantnaam.upper():
                    meha_mode = "LMDP"

            lang = "FR" if (is_orange_fr or klantnaam.upper() in KNOWN_FRENCH_CLIENTS or any(
                w in klantnaam.upper() for w in ["SPRL", "SRL", "CLÔTURES", "CLOTURES"]
            )) else "NL"

            is_anma = "ANMABETON" in klantnaam.upper()
            email_addr = "anmabeton@hotmail.be" if is_anma else ""
            contactpersoon = "Anja en Mario" if is_anma else ""
            greeting = (
                "Goedemiddag Anja,\nGoedemiddag Mario"
                if is_anma
                else ""
            )

            tabs = determine_tabs_for_customer(row_dict, current_group)
            active = current_group in ("STANDAARD_ROOD", "CATEGORIE_BLAUW", "SPECIALS")

            cust_obj = {
                "id": f"R{r_idx:03d}",
                "row_nr": r_idx,
                "actief": active,
                "groep": current_group,
                "klantnr": klantnr,
                "klantnaam": klantnaam,
                "taal": lang,
                "contactpersoon": contactpersoon,
                "email": email_addr,
                "aanspreking": greeting,
                "korting_rp": rp_disc,
                "korting_rp_note": rp_note,
                "korting_vpi": round(float(row_dict.get("G", "0").replace(",", ".")) / 100.0, 6)
                if row_dict.get("G", "").replace(",", ".").replace("-", "").isdigit()
                else 0.0,
                "korting_band_stuk": band_info["stuk_pct"],
                "korting_band_pallet": band_info["pallet_pct"],
                "band_op_aanvraag": band_info["op_aanvraag"],
                "korting_bph_pallet": bph_pct,
                "korting_ep_lt10": ep_1,
                "korting_ep_ge10": ep_10,
                "toeslag_op": op_pct,
                "toebeh_palletprijzen": str(row_dict.get("F", "")).strip().upper() == "X",
                "special_vpu": str(row_dict.get("J", "")).strip().upper() == "X",
                "meha_mode": meha_mode,
                "pk_apart": str(row_dict.get("N", "")).strip().upper() == "X",
                "special_pres": str(row_dict.get("D", "")).strip().upper() == "X",
                "special_verpakt": str(row_dict.get("E", "")).strip().upper() == "X",
                "special_vpb": str(row_dict.get("H", "")).strip().upper() == "X",
                "special_schets": str(row_dict.get("I", "")).strip().upper() == "X",
                "geen_meerkost_7016": geen_meerkost_7016,
                "opmerking": q_note,
                "tabbladen": tabs,
            }
            if not cust_obj["aanspreking"]:
                cust_obj["aanspreking"] = format_smart_greeting(cust_obj)
            customers.append(cust_obj)

        return customers


def save_config_json(customers, path=CONFIG_JSON_PATH):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(customers, f, indent=2, ensure_ascii=False)


def _extract_tab_code_from_header(header_text):
    """Haalt de tabbladcode (bv. 'RP V 2', 'VP + VOET', 'MAGNELUS', 'PK DS') uit Nicks kolomkop."""
    h = str(header_text or "").strip()
    if not h or "tabblad zichtbaar" not in h.lower():
        return None
    m = re.search(r"\(([^()]+)\)", h)
    if m:
        code = m.group(1).strip()
    else:
        code = re.sub(r"\s*tabblad\s+zichtbaar.*$", "", h, flags=re.IGNORECASE).strip()
    if code.upper().replace(" ", "") == "VP+VOET":
        return "VP + VOET"
    if code.upper().replace(" ", "") == "PKDS":
        return "PK DS"
    return code


def _fmt_pct_nl(dec_val):
    """Formatteert bv. 0.532 -> '53,2' en 0.55 -> '55' (exact Nicks Excel-notatie)."""
    v = round(float(dec_val) * 100.0, 2)
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.2f}".rstrip("0").rstrip(".").replace(".", ",")


def _read_ooxml_sheet_rows(z, sheet_target, ss):
    """Leest alle rijen uit een OOXML worksheet als {row_idx: {col_letter: str_value}}."""
    ns = {"main": NS_MAIN}
    sh_xml = ET.fromstring(z.read(sheet_target))
    rows_out = {}
    for r in sh_xml.findall(".//main:row", ns):
        if str(r.attrib.get("hidden", "")).strip().lower() in ("1", "true"):
            continue
        r_idx = int(r.attrib.get("r", "0"))
        row_vals = {}
        seq_col = 1
        for c in r.findall("main:c", ns):
            ref = c.attrib.get("r", "")
            col, _ = split_cell_ref(ref)
            if not col:
                col = idx_to_col(seq_col)
            seq_col = col_to_idx(col) + 1
            ctype = c.attrib.get("t")
            v_el = c.find("main:v", ns)
            is_t = c.find(".//main:t", ns)
            if ctype == "s" and v_el is not None and v_el.text and v_el.text.isdigit():
                idx_s = int(v_el.text)
                val = ss[idx_s] if 0 <= idx_s < len(ss) else ""
            elif ctype == "inlineStr" and is_t is not None:
                val = "".join(t.text or "" for t in c.findall(".//main:t", ns))
            elif v_el is not None and v_el.text is not None:
                val = v_el.text
            elif is_t is not None and is_t.text is not None:
                val = is_t.text
            else:
                val = ""
            s_val = str(val).strip()
            if s_val != "":
                row_vals[col] = s_val
        if row_vals:
            rows_out[r_idx] = row_vals
    return rows_out


def _parse_5tab_klantenconfig_from_zip(z, ss, sheet_entries):
    """
    Leest Nicks nieuwe 5-tab Master Klantenconfiguratie in:
      CATEGORIE ROOD, CATEGORIE BLAUW, SPECIALS, INACTIEF, SPORADISCH
    """
    sheet_group_map = {
        "CATEGORIE ROOD": ("STANDAARD_ROOD", True),
        "CATEGORIE BLAUW": ("CATEGORIE_BLAUW", True),
        "SPECIALS": ("SPECIALS", True),
        "INACTIEF": ("INACTIEF", False),
        "SPORADISCH": ("SPORADISCH", False),
    }
    customers = []
    seq_nr = 1

    for sh_name, sh_target in sheet_entries:
        sh_upper = sh_name.strip().upper()
        matched_key = None
        for key in sheet_group_map:
            if sh_upper == key or key in sh_upper:
                matched_key = key
                break
        if not matched_key:
            continue

        base_group, is_active = sheet_group_map[matched_key]
        rows_map = _read_ooxml_sheet_rows(z, sh_target, ss)
        if not rows_map:
            continue

        # Zoek de kolomkoppen-rij (standaard rij 3, met 'Klantnaam' of 'tabblad zichtbaar')
        hdr_row_idx = 3
        for cand_r in (3, 2, 1, 4):
            joined = " ".join(rows_map.get(cand_r, {}).values()).lower()
            if "klantnaam" in joined or "tabblad zichtbaar" in joined:
                hdr_row_idx = cand_r
                break
        hdr_cells = rows_map.get(hdr_row_idx, {})

        col_klantnr = "A"
        col_klantnaam = "B"
        tab_cols = []  # [(col_letter, tab_code)]
        col_rp = None
        col_toebeh_pal = None
        col_vpi = None
        col_vpu = None
        col_meha = None
        col_band = None
        col_bph = None
        col_poorten = None
        col_ral7016 = None
        col_taal = None
        col_contact = None
        col_mail = None
        col_todo = None
        col_aanspr = None

        for col_let, h_txt in sorted(hdr_cells.items(), key=lambda kv: col_to_idx(kv[0])):
            hl = h_txt.lower().strip()
            tab_code = _extract_tab_code_from_header(h_txt)
            if tab_code:
                tab_cols.append((col_let, tab_code))
            elif "klantnr" in hl:
                col_klantnr = col_let
            elif "klantnaam" in hl:
                col_klantnaam = col_let
            elif "korting" in hl and "rp" in hl:
                col_rp = col_let
            elif "palletprijzen" in hl and "toebeh" in hl:
                col_toebeh_pal = col_let
            elif "korting" in hl and "vpi" in hl:
                col_vpi = col_let
            elif "speciale prijzen vpu" in hl or ("vpu" in hl and "specia" in hl):
                col_vpu = col_let
            elif "meha" in hl:
                col_meha = col_let
            elif "korting" in hl and "band" in hl:
                col_band = col_let
            elif "korting" in hl and "bph" in hl:
                col_bph = col_let
            elif "korting" in hl and ("ep" in hl or "poort" in hl):
                col_poorten = col_let
            elif "7016" in hl:
                col_ral7016 = col_let
            elif hl == "taal" or "taal" in hl:
                col_taal = col_let
            elif "mailadres" in hl or "e-mail" in hl:
                col_mail = col_let
            elif "contactpers" in hl:
                col_contact = col_let
            elif "to do" in hl or "todo" in hl or "opmerking" in hl:
                col_todo = col_let
            elif "aanspreking" in hl:
                col_aanspr = col_let

        cur_group = base_group
        cur_active = is_active

        for r_idx in sorted(k for k in rows_map.keys() if k > hdr_row_idx):
            rv = rows_map[r_idx]
            klantnaam_raw = rv.get(col_klantnaam, "").strip()
            klantnr = rv.get(col_klantnr, "").strip()
            if not klantnaam_raw and not klantnr:
                continue

            if "NIET MEER ACTIEF" in klantnaam_raw.upper() and not klantnr:
                cur_group = "STOPGEZET"
                cur_active = False
                continue

            klantnaam = klantnaam_raw
            if any(c["klantnaam"] == klantnaam for c in customers):
                klantnaam = f"{klantnaam} ({cur_group})"

            def _is_marked(c_let):
                if not c_let:
                    return False
                v = rv.get(c_let, "").strip().upper()
                return v not in ("", "-", "NEE", "NO", "0", "FALSE")

            tabs = [t_code for c_let, t_code in tab_cols if _is_marked(c_let)]
            if not tabs:
                tabs = [t[0] for t in STANDARD_TABS_META]

            rp_disc, rp_note = parse_rp_discount(rv.get(col_rp)) if col_rp else (0.0, "")
            vpi_disc, vpi_note = parse_rp_discount(rv.get(col_vpi)) if col_vpi else (0.0, "")

            band_raw = rv.get(col_band, "") if col_band else ""
            if band_raw:
                band_info = parse_band_discount(band_raw)
            else:
                band_info = {"stuk_pct": 0.0, "pallet_pct": 0.0, "op_aanvraag": False, "raw": ""}

            bph_raw = rv.get(col_bph, "") if col_bph else ""
            bph_pct = parse_band_discount(bph_raw)["pallet_pct"] if bph_raw else 0.0

            ep_raw = rv.get(col_poorten, "") if col_poorten else ""
            ep_1, ep_10, _ = parse_ep_dp_discount(ep_raw)

            meha_mode = "STANDAARD"
            if col_meha:
                mv = rv.get(col_meha, "").strip().upper()
                if mv in ("LENAERS", "LMDP"):
                    meha_mode = mv
                elif mv in ("X", "JA", "1", "TRUE"):
                    if "LENAERS" in klantnaam.upper():
                        meha_mode = "LENAERS"
                    elif "DE PRIL" in klantnaam.upper() or "LM" in klantnaam.upper():
                        meha_mode = "LMDP"
                    else:
                        meha_mode = "LENAERS"

            taal_raw = rv.get(col_taal, "").strip().upper() if col_taal else ""
            if taal_raw in ("NL", "FR"):
                lang = taal_raw
            else:
                lang = "FR" if klantnaam.upper() in KNOWN_FRENCH_CLIENTS else "NL"

            contact = rv.get(col_contact, "").strip() if col_contact else ""
            email_addr = rv.get(col_mail, "").strip() if col_mail else ""
            todo_txt = rv.get(col_todo, "").strip() if col_todo else ""
            custom_aanspr = rv.get(col_aanspr, "").strip() if col_aanspr else ""
            aanspr = "\n".join(p.strip() for p in custom_aanspr.split("/") if p.strip()) if custom_aanspr else ""

            cid = f"C{seq_nr:03d}"
            cust_obj = {
                "id": cid,
                "row_nr": seq_nr,
                "actief": cur_active,
                "groep": cur_group,
                "klantnr": klantnr,
                "klantnaam": klantnaam,
                "taal": lang,
                "contactpersoon": contact,
                "email": email_addr,
                "aanspreking": aanspr,
                "korting_rp": rp_disc,
                "korting_rp_note": rp_note,
                "korting_vpi": vpi_disc,
                "korting_vpi_note": vpi_note,
                "korting_band_stuk": band_info["stuk_pct"],
                "korting_band_pallet": band_info["pallet_pct"],
                "band_op_aanvraag": band_info["op_aanvraag"],
                "korting_bph_pallet": bph_pct,
                "korting_ep_lt10": ep_1,
                "korting_ep_ge10": ep_10,
                "korting_ep_raw": ep_raw,
                "toeslag_op": 0.05,
                "toebeh_palletprijzen": _is_marked(col_toebeh_pal),
                "special_vpu": _is_marked(col_vpu),
                "meha_mode": meha_mode,
                "pk_apart": any(t in tabs for t in ("PK", "PK DS", "PP SETS", "SLOTEN")),
                "special_pres": "RP PRES" in tabs,
                "special_verpakt": any(t in tabs for t in ("RP V 2", "RP V 30", "RP VP 1", "RP VERPAKT")),
                "special_vpb": "VPB" in tabs,
                "special_schets": "RP SCHETS" in tabs,
                "geen_meerkost_7016": _is_marked(col_ral7016),
                "todo_verkoop": todo_txt,
                "opmerking": todo_txt,
                "tabbladen": tabs,
            }
            if not cust_obj["aanspreking"]:
                cust_obj["aanspreking"] = format_smart_greeting(cust_obj)
            customers.append(cust_obj)
            seq_nr += 1

    return customers


def read_master_klantenconfig_excel(xlsx_path=MASTER_EXCEL_PATH):
    """
    Leest het oude 1-tab formaat van 00_MASTER_KLANTENCONFIG.xlsx in (backwards compatibility).
    Geeft None terug wanneer het bestand Nicks nieuwe 5-tab formaat is.
    """
    if not os.path.exists(xlsx_path):
        return None
    ns = {"main": NS_MAIN}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(".//main:si", ns):
                ss.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
        sheet_els = wb_xml.findall(".//main:sheet", ns)
        if not sheet_els:
            return None
        sheet_names_up = {sh.attrib.get("name", "").strip().upper() for sh in sheet_els}
        if any(k in sheet_names_up for k in ("CATEGORIE ROOD", "CATEGORIE BLAUW", "SPECIALS")):
            return None
        first_sh = sheet_els[0]
        rid = first_sh.attrib.get(f"{{{NS_REL}}}id")
        target = "xl/" + rid_to_target[rid].lstrip("/")
        rows_map = _read_ooxml_sheet_rows(z, target, ss)
        if 1 not in rows_map:
            return None
        headers = {v: k for k, v in rows_map[1].items() if v}
        if "ID" not in headers and "Actieve Tabbladen" not in headers:
            return None
        rows_by_id = {}
        for r_idx in sorted(k for k in rows_map.keys() if k > 1):
            rv = rows_map[r_idx]
            cid = rv.get(headers.get("ID", "A"), "")
            if cid:
                rows_by_id[cid] = (headers, rv)
        return rows_by_id


def parse_master_klantenconfig_complete(xlsx_path=MASTER_EXCEL_PATH):
    """
    Reconstrueert de volledige klantenlijst rechtstreeks vanuit 00_MASTER_KLANTENCONFIG.xlsx
    (ondersteunt zowel Nicks nieuwe 5-tab formaat als het eerdere 1-tab formaat).
    """
    if not os.path.exists(xlsx_path):
        return []
    ns = {"main": NS_MAIN}
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ss = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_xml = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_xml.findall(".//main:si", ns):
                ss.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
        sheet_entries = [
            (sh.attrib.get("name", ""), "xl/" + rid_to_target[sh.attrib.get(f"{{{NS_REL}}}id", "")].lstrip("/"))
            for sh in wb_xml.findall(".//main:sheet", ns)
            if sh.attrib.get(f"{{{NS_REL}}}id", "") in rid_to_target
        ]
        sheet_names_up = {n.strip().upper() for n, _ in sheet_entries}
        if any(k in sheet_names_up for k in ("CATEGORIE ROOD", "CATEGORIE BLAUW", "SPECIALS")):
            return _parse_5tab_klantenconfig_from_zip(z, ss, sheet_entries)

    # Fallback: eerder 1-tab Studio formaat
    rows_by_id = read_master_klantenconfig_excel(xlsx_path)
    if not rows_by_id:
        return []
    customers = []
    for idx, (cid, (hdr, rv)) in enumerate(rows_by_id.items(), start=4):
        def g(col_name, default=""):
            col_let = hdr.get(col_name)
            return rv.get(col_let, default) if col_let else default

        def gf(col_name, default=0.0):
            try:
                return round(float(g(col_name, str(default)).replace(",", ".")) / 100.0, 6)
            except ValueError:
                return default

        tabs_raw = g("Actieve Tabbladen", "")
        tabs = [t.strip() for t in tabs_raw.split(",") if t.strip()]
        if not tabs:
            tabs = [t[0] for t in STANDARD_TABS_META]

        aanspr_raw = g("Aanspreking Mail", "")
        aanspr = "\n".join(p.strip() for p in aanspr_raw.split("/") if p.strip())

        m = re.search(r"\d+", cid)
        row_nr = int(m.group(0)) if m else idx
        opm = g("Speciale Opmerkingen", "")

        cust = {
            "id": cid,
            "row_nr": row_nr,
            "actief": g("Actief", "JA").upper() == "JA",
            "groep": g("Groep", "STANDAARD_ROOD"),
            "klantnr": g("Klantnr (Dynamics F&O)", "") or g("Klantnr (Navision)", ""),
            "klantnaam": g("Klantnaam", ""),
            "taal": g("Taal", "NL").upper() or "NL",
            "contactpersoon": g("Contactpersoon (Voornaam)", ""),
            "email": g("E-mailadres", ""),
            "aanspreking": aanspr,
            "korting_rp": gf("% Korting RP/SP", 0.0),
            "korting_rp_note": "",
            "korting_vpi": gf("% Korting VPI", 0.0),
            "korting_vpi_note": "",
            "korting_band_stuk": gf("% Korting Band (1st)", 0.0),
            "korting_band_pallet": gf("% Korting Band (Pallet)", 0.05),
            "band_op_aanvraag": g("Band Op Aanvraag", "NEE").upper() == "JA",
            "korting_bph_pallet": gf("% Korting BPH (Pallet)", 0.05),
            "korting_ep_lt10": gf("% Korting Poorten (<10)", 0.0),
            "korting_ep_ge10": gf("% Korting Poorten (>=10)", 0.0),
            "korting_ep_raw": "",
            "toeslag_op": gf("% Toeslag Los (OP)", 0.05),
            "toebeh_palletprijzen": g("Toebeh. Palletprijzen", "NEE").upper() == "JA",
            "special_vpu": g("Speciale VPU Tabel", "NEE").upper() == "JA",
            "meha_mode": g("MEHA Prijskolom", "STANDAARD") or "STANDAARD",
            "pk_apart": g("PK/PP/Sloten Apart", "NEE").upper() == "JA",
            "special_pres": g("Speciale RP PRES", "NEE").upper() == "JA",
            "special_verpakt": g("Speciale RP VERPAKT", "NEE").upper() == "JA",
            "special_vpb": g("Speciale VPB", "NEE").upper() == "JA",
            "special_schets": g("Speciale RP SCHETS", "NEE").upper() == "JA",
            "geen_meerkost_7016": g("Geen Meerkost RAL 7016", "NEE").upper() == "JA",
            "todo_verkoop": opm,
            "opmerking": opm,
            "tabbladen": tabs,
        }
        if not cust["aanspreking"]:
            cust["aanspreking"] = format_smart_greeting(cust)
        customers.append(cust)
    return customers


def inspect_bron_preflight(bron_path):
    """
    Snelle 0-dependency preflight-scan van de actieve Prijsberekening-bronfile:
    telt tabbladen, spoort #VALUE!/formulefouten op en telt 'Nog aanmaken'-artikelen.
    """
    if not bron_path or not os.path.exists(bron_path):
        return {"sheet_count": 0, "error_cells": [], "nog_aanmaken_count": 0}
    try:
        with zipfile.ZipFile(bron_path, "r") as z:
            ssm = SharedStringsManager(z.read("xl/sharedStrings.xml"))
            wb_root = ET.fromstring(z.read("xl/workbook.xml"))
            rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
            rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}
            sheets = [
                (sh.attrib.get("name", ""), "xl/" + rid_to_target[sh.attrib.get(f"{{{NS_REL}}}id", "")].lstrip("/"))
                for sh in wb_root.findall(f".//{{{NS_MAIN}}}sheet")
                if sh.attrib.get(f"{{{NS_REL}}}id", "") in rid_to_target
            ]
            error_rows_seen = set()
            error_cells = []
            nog_aanmaken_count = 0
            for sh_name, target in sheets:
                if sh_name == "Welkom" or target not in z.namelist():
                    continue
                sh_root = ET.fromstring(z.read(target))
                rmap = build_row_map(sh_root)
                for r_idx in sorted(rmap.keys()):
                    if r_idx < 7:
                        continue
                    _, cmap = rmap[r_idx]
                    art_col = "B" if sh_name in ("VDM GP", "VLP GP") else "A"
                    oms_col = "D" if sh_name in ("VDM GP", "VLP GP") else "C"
                    art_val = str(get_cell_val(cmap.get(art_col), ssm) or "").strip()
                    oms_val = str(get_cell_val(cmap.get(oms_col), ssm) or "").strip()
                    if "aanmaken" in art_val.lower():
                        nog_aanmaken_count += 1
                    for col_k, c_el in cmap.items():
                        v_txt = str(get_cell_val(c_el, ssm) or "").strip()
                        if c_el.attrib.get("t") == "e" or v_txt.startswith(("#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#N/A")):
                            rk = (sh_name, r_idx)
                            if rk not in error_rows_seen:
                                error_rows_seen.add(rk)
                                error_cells.append({
                                    "sheet": sh_name,
                                    "row": r_idx,
                                    "cell": f"{col_k}{r_idx}",
                                    "omschrijving": oms_val or art_val,
                                    "error": v_txt or "#ERROR!",
                                })
            return {
                "sheet_count": len(sheets),
                "error_cells": error_cells,
                "nog_aanmaken_count": nog_aanmaken_count,
            }
    except Exception:
        return {"sheet_count": 0, "error_cells": [], "nog_aanmaken_count": 0}


def get_files_status():
    """Controleert of de 2 verplichte gevoelige Excel-bestanden aanwezig zijn + preflight-status."""
    settings = load_campaign_settings()
    os.makedirs(RAW_DIR, exist_ok=True)
    bron_nl_name = settings.get("bron_nl", "Art. Prijzen_BRON_20260601.xlsx")
    bron_fr_name = settings.get("bron_fr", "")
    bron_nl_path = os.path.join(RAW_DIR, bron_nl_name)

    # Als de exacte bestandsnaam niet bestaat maar er staat wel een andere *BRON*.xlsx in confidential/, pak de recentste
    if not os.path.exists(bron_nl_path):
        raw_files = sorted(
            f for f in os.listdir(RAW_DIR)
            if f.endswith(".xlsx") and "BRON" in f.upper() and "FRANS" not in f.upper() and not f.startswith("~$")
        )
        if raw_files:
            bron_nl_name = raw_files[-1]
            bron_nl_path = os.path.join(RAW_DIR, bron_nl_name)
            settings["bron_nl"] = bron_nl_name
            save_campaign_settings(settings)

    raw_fr_files = sorted(
        f for f in os.listdir(RAW_DIR)
        if f.endswith(".xlsx") and "FRANS" in f.upper() and not f.startswith("~$")
    )
    if raw_fr_files and (not bron_fr_name or not os.path.exists(os.path.join(RAW_DIR, bron_fr_name))):
        bron_fr_name = raw_fr_files[-1]
        settings["bron_fr"] = bron_fr_name
        save_campaign_settings(settings)

    has_bron_nl = os.path.exists(bron_nl_path)
    has_bron_fr = bool(bron_fr_name and os.path.exists(os.path.join(RAW_DIR, bron_fr_name)) and "FRANS" in bron_fr_name.upper())
    has_master_config = os.path.exists(MASTER_EXCEL_PATH) or os.path.exists(CONFIG_JSON_PATH)
    preflight = inspect_bron_preflight(bron_nl_path) if has_bron_nl else {"sheet_count": 0, "error_cells": [], "nog_aanmaken_count": 0}

    return {
        "has_bron_nl": has_bron_nl,
        "bron_nl_name": bron_nl_name if has_bron_nl else None,
        "has_bron_fr": has_bron_fr,
        "bron_fr_name": bron_fr_name if has_bron_fr else None,
        "has_master_config": has_master_config,
        "master_config_name": os.path.basename(MASTER_EXCEL_PATH) if os.path.exists(MASTER_EXCEL_PATH) else None,
        "ready": has_bron_nl and has_master_config,
        "preflight": preflight,
    }


def load_config_json(path=CONFIG_JSON_PATH):
    if not os.path.exists(path):
        if os.path.exists(MASTER_EXCEL_PATH):
            customers = parse_master_klantenconfig_complete(MASTER_EXCEL_PATH)
            save_config_json(customers, path)
            return customers
        elif os.path.exists(VOORWAARDEN_PATH):
            customers = parse_voorwaarden_excel(VOORWAARDEN_PATH)
            save_config_json(customers, path)
            generate_master_klantenconfig_excel(customers, MASTER_EXCEL_PATH)
            return customers
        else:
            return []
    with open(path, "r", encoding="utf-8") as f:
        customers = json.load(f)

    changed = False
    if os.path.exists(MASTER_EXCEL_PATH) and os.path.getmtime(MASTER_EXCEL_PATH) > os.path.getmtime(path) + 1:
        try:
            fresh = parse_master_klantenconfig_complete(MASTER_EXCEL_PATH)
            if fresh:
                # Behoud handmatig aangepaste mail-aansprekingen als contactpersoon gelijk bleef
                old_by_key = {(c.get("klantnr"), c.get("klantnaam")): c for c in customers}
                for fc in fresh:
                    prev = old_by_key.get((fc.get("klantnr"), fc.get("klantnaam")))
                    if prev and prev.get("contactpersoon") == fc.get("contactpersoon") and prev.get("aanspreking"):
                        auto_prev = format_smart_greeting({**prev, "aanspreking": ""})
                        if prev["aanspreking"] != auto_prev and ";" not in prev["aanspreking"]:
                            fc["aanspreking"] = prev["aanspreking"]
                customers = fresh
                changed = True
        except Exception:
            pass

    for c in customers:
        if "contactpersoon" not in c:
            c["contactpersoon"] = "Anja en Mario" if "ANMABETON" in c["klantnaam"].upper() else ""
            changed = True
        if "todo_verkoop" not in c:
            c["todo_verkoop"] = c.get("opmerking", "")
            changed = True
        if c.get("aanspreking", "").strip().lower() in ("", "beste,", "bonjour,") or ";" in c.get("aanspreking", ""):
            c["aanspreking"] = format_smart_greeting(c)
            changed = True
    if changed and customers:
        save_config_json(customers, path)
    return customers


def build_clean_xlsx_from_rows(sheets_data, out_path):
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        ct_parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for idx in range(1, len(sheets_data) + 1):
            ct_parts.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        ct_parts.append("</Types>")
        z.writestr("[Content_Types].xml", "".join(ct_parts))

        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )

        wb_sheets = []
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        for idx, (sh_name, _) in enumerate(sheets_data, start=1):
            safe_name = sh_name.replace("&", "&amp;").replace('"', "&quot;")
            wb_sheets.append(f'<sheet name="{safe_name}" sheetId="{idx}" r:id="rId{idx}"/>')
            wb_rels.append(
                f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
            )
        wb_rels.append(
            f'<Relationship Id="rId{len(sheets_data)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        )
        wb_rels.append("</Relationships>")
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))

        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets></workbook>',
        )

        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="2">'
            '<font><sz val="10"/><name val="Calibri"/></font>'
            '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            "</fonts>"
            '<fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1B5E20"/><bgColor indexed="64"/></patternFill></fill>'
            "</fills>"
            '<borders count="2">'
            "<border><left/><right/><top/><bottom/><diagonal/></border>"
            '<border><left style="thin"><color rgb="FFD0D7DE"/></left><right style="thin"><color rgb="FFD0D7DE"/></right>'
            '<top style="thin"><color rgb="FFD0D7DE"/></top><bottom style="thin"><color rgb="FFD0D7DE"/></bottom><diagonal/></border>'
            "</borders>"
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="2">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>'
            "</cellXfs>"
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            "</styleSheet>"
        )
        z.writestr("xl/styles.xml", styles_xml)

        for idx, (sh_name, rows) in enumerate(sheets_data, start=1):
            row_xml_parts = []
            max_cols = max((len(r) for r in rows), default=1)
            cols_xml = f'<cols><col min="1" max="{max_cols}" width="18" customWidth="1"/></cols>'
            for r_i, row_vals in enumerate(rows, start=1):
                style_attr = ' s="1"' if r_i == 1 else ' s="0"'
                c_parts = []
                for c_i, val in enumerate(row_vals, start=1):
                    col_letter = idx_to_col(c_i)
                    ref = f"{col_letter}{r_i}"
                    if val is None or val == "":
                        c_parts.append(f'<c r="{ref}"{style_attr}/>')
                    elif isinstance(val, (int, float)) and not isinstance(val, bool):
                        c_parts.append(f'<c r="{ref}"{style_attr}><v>{val}</v></c>')
                    else:
                        txt = (
                            str(val)
                            .replace("&", "&amp;")
                            .replace("<", "&lt;")
                            .replace(">", "&gt;")
                        )
                        c_parts.append(
                            f'<c r="{ref}" t="inlineStr"{style_attr}><is><t>{txt}</t></is></c>'
                        )
                row_xml_parts.append(f'<row r="{r_i}">{"".join(c_parts)}</row>')
            last_col = idx_to_col(max_cols)
            auto_filter = f'<autoFilter ref="A1:{last_col}{max(1, len(rows))}"/>'
            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
                f"{cols_xml}<sheetData>{''.join(row_xml_parts)}</sheetData>{auto_filter}</worksheet>"
            )
            z.writestr(f"xl/worksheets/sheet{idx}.xml", ws_xml)


def generate_master_klantenconfig_excel(customers=None, out_path=MASTER_EXCEL_PATH):
    """
    Schrijft 00_MASTER_KLANTENCONFIG.xlsx weg in Nicks eigen 5-tab opbouw:
      1. CATEGORIE ROOD
      2. CATEGORIE BLAUW
      3. SPECIALS
      4. INACTIEF (incl. scheidingsrij 'NIET MEER ACTIEF of stopzetting activiteiten')
      5. SPORADISCH
    met sectiekoppen op rij 2, alle 47 kolomkoppen op rij 3, en bevroren koppen vanaf rij 4.
    """
    if customers is None:
        customers = load_config_json()

    row2 = [""] * 47
    row2[0] = "Klantgegevens"
    row2[2] = "Tabbladen prijslijst"
    row2[34] = "Kortingen en voorwaarden"
    row2[43] = "Contactgegevens klant"
    row2[46] = "TO DO VERKOOP"

    row3 = [
        "Klantnr.",
        "Klantnaam",
        *[lbl for _, lbl in MASTER_5TAB_TAB_COLUMNS],
        "% Korting op tabladen RP ; RP V 2 ; RP V 30 ; SP ; RP VP 1",
        "Palletprijzen zichtbaar in tabblad TOEBEH",
        "% Korting VPI, VPZ",
        "Speciale prijzen VPU",
        "Speciale voorwaarde MEHA-paal",
        "% Korting op tabblad VDM BAND (volle palletten)",
        "% Korting op tabblad BPH (volle palletten)",
        "% Korting op tabblad EP ; DP ; EPDS ; DPDS ; PK ; PKDS ; PP SETS ; SLOTEN",
        "RAL 7016 dezelfde prijs als RAL 9005",
        "Taal",
        "Contactpersonen (voornaam; achternaam)",
        "Mailadres contactpersoon",
        "TO DO VERKOOP",
    ]

    def _customer_to_5tab_row(c):
        clean_naam = re.sub(
            r"\s*\((?:STANDAARD_ROOD|CATEGORIE_BLAUW|SPECIALS|INACTIEF|SPORADISCH|STOPGEZET)\)\s*$",
            "",
            c.get("klantnaam", ""),
        )
        active_tabs = set(c.get("tabbladen") or [])
        tab_marks = ["X" if code in active_tabs else "" for code, _ in MASTER_5TAB_TAB_COLUMNS]

        rp_note = str(c.get("korting_rp_note") or "").strip()
        if "blauwe lijst" in rp_note.lower() and "%" in rp_note:
            rp_cell = rp_note
        elif c.get("korting_rp", 0.0) != 0 or c.get("actief"):
            rp_cell = round(float(c.get("korting_rp", 0.0)) * 100.0, 2)
        else:
            rp_cell = ""

        vpi_note = str(c.get("korting_vpi_note") or "").strip()
        if "blauwe lijst" in vpi_note.lower() and "%" in vpi_note:
            vpi_cell = vpi_note
        elif c.get("korting_vpi", 0.0) != 0 or (c.get("actief") and c.get("groep") in ("STANDAARD_ROOD", "CATEGORIE_BLAUW")):
            vpi_cell = round(float(c.get("korting_vpi", 0.0)) * 100.0, 2)
        else:
            vpi_cell = ""

        if c.get("band_op_aanvraag"):
            band_cell = "Op aanvraag"
        elif c.get("korting_band_stuk", 0.0) > 0:
            band_cell = f"(1){_fmt_pct_nl(c['korting_band_stuk'])} - (VP){_fmt_pct_nl(c['korting_band_pallet'])}"
        elif c.get("korting_band_pallet", 0.0) > 0:
            band_cell = f"(VP) {_fmt_pct_nl(c['korting_band_pallet'])}"
        else:
            band_cell = ""

        bph_val = c.get("korting_bph_pallet", 0.0)
        bph_cell = f"(VP) {_fmt_pct_nl(bph_val)}" if bph_val > 0 else ""

        ep_raw = str(c.get("korting_ep_raw") or "").strip()
        d1 = float(c.get("korting_ep_lt10", 0.0))
        d10 = float(c.get("korting_ep_ge10", 0.0))
        if ep_raw.upper().startswith("DS "):
            ep_cell = ep_raw
        elif d1 == 0.0 and d10 == 0.0:
            ep_cell = ""
        elif abs(d1 - d10) < 1e-6:
            ep_cell = round(d1 * 100.0, 2)
        else:
            ep_cell = f"(1){_fmt_pct_nl(d1)} - (10){_fmt_pct_nl(d10)}"

        todo_val = c.get("todo_verkoop")
        if todo_val is None:
            todo_val = c.get("opmerking", "")

        return [
            c.get("klantnr", ""),
            clean_naam,
            *tab_marks,
            rp_cell,
            "X" if c.get("toebeh_palletprijzen") else "",
            vpi_cell,
            "X" if c.get("special_vpu") else "",
            "X" if c.get("meha_mode") in ("LENAERS", "LMDP") else "",
            band_cell,
            bph_cell,
            ep_cell,
            "X" if c.get("geen_meerkost_7016") else "",
            c.get("taal", "NL"),
            c.get("contactpersoon", ""),
            c.get("email", ""),
            todo_val or "",
        ]

    rood_rows = [_customer_to_5tab_row(c) for c in customers if c.get("groep") == "STANDAARD_ROOD"]
    blauw_rows = [_customer_to_5tab_row(c) for c in customers if c.get("groep") == "CATEGORIE_BLAUW"]
    spec_rows = [_customer_to_5tab_row(c) for c in customers if c.get("groep") == "SPECIALS"]
    inact_only = [_customer_to_5tab_row(c) for c in customers if c.get("groep") == "INACTIEF"]
    stop_only = [_customer_to_5tab_row(c) for c in customers if c.get("groep") == "STOPGEZET"]
    inact_rows = list(inact_only)
    if stop_only:
        sep = [""] * 47
        sep[1] = "NIET MEER ACTIEF of stopzetting activiteiten"
        inact_rows.append(sep)
        inact_rows.extend(stop_only)
    spor_rows = [
        _customer_to_5tab_row(c)
        for c in customers
        if c.get("groep") not in ("STANDAARD_ROOD", "CATEGORIE_BLAUW", "SPECIALS", "INACTIEF", "STOPGEZET")
    ]

    tab_specs = [
        ("CATEGORIE ROOD", "CATEGORIE ROOD", "FFC00000", rood_rows),
        ("CATEGORIE BLAUW", "CATEGORIE BLAUW", "FF1F4E78", blauw_rows),
        ("SPECIALS", "SPECIALS", "FF7030A0", spec_rows),
        ("INACTIEF", "INACTIEVE KLANTEN", "FF595959", inact_rows),
        ("SPORADISCH", "SPORADISCHE KLANT", "FFBF8F00", spor_rows),
    ]

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        ct_parts = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '<Default Extension="xml" ContentType="application/xml"/>',
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for idx in range(1, len(tab_specs) + 1):
            ct_parts.append(
                f'<Override PartName="/xl/worksheets/sheet{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        ct_parts.append("</Types>")
        z.writestr("[Content_Types].xml", "".join(ct_parts))

        z.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>",
        )

        wb_sheets = []
        wb_rels = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        for idx, (sh_name, _, _, _) in enumerate(tab_specs, start=1):
            safe_name = sh_name.replace("&", "&amp;").replace('"', "&quot;")
            wb_sheets.append(f'<sheet name="{safe_name}" sheetId="{idx}" r:id="rId{idx}"/>')
            wb_rels.append(
                f'<Relationship Id="rId{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{idx}.xml"/>'
            )
        wb_rels.append(
            f'<Relationship Id="rId{len(tab_specs)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        )
        wb_rels.append("</Relationships>")
        z.writestr("xl/_rels/workbook.xml.rels", "".join(wb_rels))

        z.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f'<sheets>{"".join(wb_sheets)}</sheets></workbook>',
        )

        # Cell styles: 0=data links, 1=data gecentreerd (X-vlaggen), 2=titel rij 1, 3=sectiekop rij 2, 4=kolomkop rij 3
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="4">'
            '<font><sz val="10"/><name val="Calibri"/></font>'
            '<font><b/><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>'
            '<font><b/><sz val="13"/><color rgb="FF0F172A"/><name val="Calibri"/></font>'
            '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
            "</fonts>"
            '<fills count="4">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FF1B5E20"/><bgColor indexed="64"/></patternFill></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
            "</fills>"
            '<borders count="2">'
            "<border><left/><right/><top/><bottom/><diagonal/></border>"
            '<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right>'
            '<top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>'
            "</borders>"
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="5">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
            '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>'
            '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
            '<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
            "</cellXfs>"
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            "</styleSheet>"
        )
        z.writestr("xl/styles.xml", styles_xml)

        cols_xml = (
            "<cols>"
            '<col min="1" max="1" width="14" customWidth="1"/>'
            '<col min="2" max="2" width="30" customWidth="1"/>'
            '<col min="3" max="34" width="11" customWidth="1"/>'
            '<col min="35" max="43" width="18" customWidth="1"/>'
            '<col min="44" max="44" width="8" customWidth="1"/>'
            '<col min="45" max="45" width="32" customWidth="1"/>'
            '<col min="46" max="46" width="38" customWidth="1"/>'
            '<col min="47" max="47" width="40" customWidth="1"/>'
            "</cols>"
        )
        merges_xml = (
            '<mergeCells count="4">'
            '<mergeCell ref="A2:B2"/>'
            '<mergeCell ref="C2:AH2"/>'
            '<mergeCell ref="AI2:AQ2"/>'
            '<mergeCell ref="AR2:AT2"/>'
            "</mergeCells>"
        )

        for idx, (sh_name, title_txt, tab_rgb, data_rows) in enumerate(tab_specs, start=1):
            row1 = [""] * 47
            row1[0] = title_txt
            all_rows = [row1, row2, row3, *data_rows]
            row_xml_parts = []
            for r_i, row_vals in enumerate(all_rows, start=1):
                ht_attr = ' ht="24" customHeight="1"' if r_i in (1, 2) else (' ht="44" customHeight="1"' if r_i == 3 else "")
                c_parts = []
                for c_i, val in enumerate(row_vals, start=1):
                    col_letter = idx_to_col(c_i)
                    ref = f"{col_letter}{r_i}"
                    if r_i == 1:
                        s_idx = "2"
                    elif r_i == 2:
                        s_idx = "3"
                    elif r_i == 3:
                        s_idx = "4"
                    elif 3 <= c_i <= 34 or c_i in (36, 38, 39, 43, 44):
                        s_idx = "1"
                    else:
                        s_idx = "0"
                    if val is None or val == "":
                        c_parts.append(f'<c r="{ref}" s="{s_idx}"/>')
                    elif isinstance(val, (int, float)) and not isinstance(val, bool):
                        c_parts.append(f'<c r="{ref}" s="{s_idx}"><v>{val}</v></c>')
                    else:
                        txt = (
                            str(val)
                            .replace("&", "&amp;")
                            .replace("<", "&lt;")
                            .replace(">", "&gt;")
                        )
                        c_parts.append(f'<c r="{ref}" s="{s_idx}" t="inlineStr"><is><t>{txt}</t></is></c>')
                row_xml_parts.append(f'<row r="{r_i}"{ht_attr}>{"".join(c_parts)}</row>')

            last_row = max(3, len(all_rows))
            ws_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                f'<sheetPr><tabColor rgb="{tab_rgb}"/></sheetPr>'
                '<sheetViews><sheetView workbookViewId="0">'
                '<pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozen"/>'
                "</sheetView></sheetViews>"
                f"{cols_xml}<sheetData>{''.join(row_xml_parts)}</sheetData>"
                f'<autoFilter ref="A3:AU{last_row}"/>'
                f"{merges_xml}"
                "</worksheet>"
            )
            z.writestr(f"xl/worksheets/sheet{idx}.xml", ws_xml)

    return out_path


# ==============================================================================
# KERN-ENGINE: GENEREER 100% GEZUIVERDE KLANT-EXCEL VANUIT DE BRONFILE
# ==============================================================================

class SharedStringsManager:
    def __init__(self, xml_bytes):
        self.ns = {"main": NS_MAIN}
        self.root = ET.fromstring(xml_bytes)
        self.strings = []
        self.str_to_idx = {}
        for idx, si in enumerate(self.root.findall("main:si", self.ns)):
            txt = "".join(t.text or "" for t in si.findall(".//main:t", self.ns))
            self.strings.append(txt)
            if txt not in self.str_to_idx:
                self.str_to_idx[txt] = idx

    def get(self, idx):
        if 0 <= idx < len(self.strings):
            return self.strings[idx]
        return ""

    def get_or_add(self, text):
        text = str(text)
        if text in self.str_to_idx:
            return self.str_to_idx[text]
        idx = len(self.strings)
        self.strings.append(text)
        self.str_to_idx[text] = idx
        si = ET.SubElement(self.root, f"{{{NS_MAIN}}}si")
        t = ET.SubElement(si, f"{{{NS_MAIN}}}t")
        if text.startswith(" ") or text.endswith(" "):
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
        return idx

    def to_bytes(self, total_refs=None):
        if total_refs is not None:
            self.root.set("count", str(int(total_refs)))
        elif "count" in self.root.attrib:
            del self.root.attrib["count"]
        self.root.set("uniqueCount", str(len(self.strings)))
        return serialize_ooxml_part(self.root)


def get_cell_val(c_el, ssm):
    if c_el is None:
        return None
    ctype = c_el.attrib.get("t")
    v_el = c_el.find(f"{{{NS_MAIN}}}v")
    if v_el is None or v_el.text is None:
        return None
    if ctype == "s" and v_el.text.isdigit():
        return ssm.get(int(v_el.text))
    return v_el.text


def get_cell_float(c_el, ssm):
    val = get_cell_val(c_el, ssm)
    if val is None:
        return None
    try:
        return float(val)
    except ValueError:
        return None


def set_cell_number(c_el, num_val):
    if "t" in c_el.attrib:
        del c_el.attrib["t"]
    f_el = c_el.find(f"{{{NS_MAIN}}}f")
    if f_el is not None:
        c_el.remove(f_el)
    v_el = c_el.find(f"{{{NS_MAIN}}}v")
    if v_el is None:
        v_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}v")
    v_el.text = repr(float(num_val)) if isinstance(num_val, float) else str(num_val)


def set_cell_string(c_el, text_val, ssm):
    f_el = c_el.find(f"{{{NS_MAIN}}}f")
    if f_el is not None:
        c_el.remove(f_el)
    c_el.set("t", "s")
    v_el = c_el.find(f"{{{NS_MAIN}}}v")
    if v_el is None:
        v_el = ET.SubElement(c_el, f"{{{NS_MAIN}}}v")
    v_el.text = str(ssm.get_or_add(text_val))


def build_row_map(sh_root):
    rmap = {}
    for r_el in sh_root.findall(f".//{{{NS_MAIN}}}row"):
        r_idx = int(r_el.attrib.get("r", "0"))
        cmap = {}
        for c_el in r_el.findall(f"{{{NS_MAIN}}}c"):
            col, _ = split_cell_ref(c_el.attrib.get("r", ""))
            if col:
                cmap[col] = c_el
        rmap[r_idx] = (r_el, cmap)
    return rmap


def _color_attrib_key(attrib):
    if not attrib:
        return None
    rgb = (attrib.get("rgb") or "").upper()
    theme = attrib.get("theme")
    tint = attrib.get("tint")
    indexed = attrib.get("indexed")
    if rgb:
        return ("rgb", rgb[-6:] if len(rgb) >= 6 else rgb)
    if theme is not None:
        return ("theme", str(theme), f"{float(tint):.4f}" if tint is not None else "")
    if indexed is not None:
        return ("indexed", str(indexed))
    return None


def _is_dark_rgb(rgb_hex):
    s = (rgb_hex or "").strip().lstrip("#").upper()
    if len(s) == 8:
        s = s[2:]
    if len(s) != 6:
        return False
    try:
        r, g, b = int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except ValueError:
        return False
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    return lum < 145.0


def _ensure_welkom_fill_style(tab_color_attrib, fill_key_to_style, plain_style_a, light_xf_idx, dark_xf_idx, styles_ctx):
    """Zoek of maak een celstijl voor het Welkom-tabbladlabel met exact dezelfde kleur als het tabblad."""
    ckey = _color_attrib_key(tab_color_attrib)
    if ckey is None:
        return plain_style_a
    if ckey in fill_key_to_style:
        return fill_key_to_style[ckey]
    if styles_ctx is None or styles_ctx.get("root") is None:
        return light_xf_idx or plain_style_a

    styles_root = styles_ctx["root"]
    fills_el = styles_root.find(f"{{{NS_MAIN}}}fills")
    xfs_el = styles_root.find(f"{{{NS_MAIN}}}cellXfs")
    if fills_el is None or xfs_el is None:
        return light_xf_idx or plain_style_a

    # 1. Voeg een solid patternFill met exact de tabbladkleur toe
    new_fill = ET.SubElement(fills_el, f"{{{NS_MAIN}}}fill")
    pf = ET.SubElement(new_fill, f"{{{NS_MAIN}}}patternFill", {"patternType": "solid"})
    fg_attrib = {}
    for k in ("rgb", "theme", "tint", "indexed"):
        if k in tab_color_attrib:
            fg_attrib[k] = tab_color_attrib[k]
    ET.SubElement(pf, f"{{{NS_MAIN}}}fgColor", fg_attrib)
    ET.SubElement(pf, f"{{{NS_MAIN}}}bgColor", {"indexed": "64"})
    new_fill_id = len(fills_el) - 1
    fills_el.set("count", str(len(fills_el)))

    # 2. Kloon de passende Welkom-stijl (witte tekst op donkere kleur zoals rood, zwarte tekst op lichte kleur)
    use_dark = bool(ckey[0] == "rgb" and _is_dark_rgb(ckey[1]))
    tmpl_idx_str = dark_xf_idx if (use_dark and dark_xf_idx is not None) else (light_xf_idx or dark_xf_idx)
    xfs_list = list(xfs_el)
    if tmpl_idx_str is not None and int(tmpl_idx_str) < len(xfs_list):
        base_xf = xfs_list[int(tmpl_idx_str)]
        new_xf = ET.fromstring(ET.tostring(base_xf, encoding="utf-8"))
    else:
        new_xf = ET.Element(f"{{{NS_MAIN}}}xf", {"numFmtId": "0", "fontId": "0", "borderId": "0", "xfId": "0"})
    new_xf.set("fillId", str(new_fill_id))
    new_xf.set("applyFill", "1")
    xfs_el.append(new_xf)
    new_xf_idx = str(len(xfs_el) - 1)
    xfs_el.set("count", str(len(xfs_el)))

    styles_ctx["modified"] = True
    fill_key_to_style[ckey] = new_xf_idx
    return new_xf_idx


def apply_customer_to_sheet(sh_name, sh_root, customer, ssm, rp_netto_map, settings=None,
                            sheet_tab_colors=None, styles_ctx=None, ordered_tabs=None):
    rmap = build_row_map(sh_root)
    klantnaam = customer["klantnaam"].replace(" (SPECIALS)", "").replace(" (STANDAARD_ROOD)", "")
    dvars = get_date_variables((settings or {}).get("ingangsdatum_iso", "2026-06-01"))

    if sh_name == "Welkom":
        if 6 in rmap and "C" in rmap[6][1]:
            set_cell_string(rmap[6][1]["C"], klantnaam, ssm)
        if 7 in rmap and "I" in rmap[7][1]:
            set_cell_string(rmap[7][1]["I"], f"Vanaf {dvars['ingangsdatum_ddmmyyyy']}", ssm)
        active_tabs = list(ordered_tabs) if ordered_tabs is not None else [t for t in customer["tabbladen"] if t != "Welkom"]
        sheet_data = sh_root.find(f"{{{NS_MAIN}}}sheetData")

        # Lees de originele kleur- en tekststijlen van de Welkom-rijen (r >= 9) vóór we ze heropbouwen
        default_style_a = rmap.get(9, (None, {}))[1].get("A").attrib.get("s") if 9 in rmap and "A" in rmap[9][1] else None
        default_style_b = rmap.get(9, (None, {}))[1].get("B").attrib.get("s") if 9 in rmap and "B" in rmap[9][1] else None
        plain_style_a = None
        light_xf_idx = None
        dark_xf_idx = None
        fill_key_to_style = {}
        orig_tab_style_a = {}
        orig_tab_style_b = {}

        styles_root = (styles_ctx or {}).get("root")
        fills_list = list(styles_root.find(f"{{{NS_MAIN}}}fills")) if styles_root is not None and styles_root.find(f"{{{NS_MAIN}}}fills") is not None else []
        xfs_list = list(styles_root.find(f"{{{NS_MAIN}}}cellXfs")) if styles_root is not None and styles_root.find(f"{{{NS_MAIN}}}cellXfs") is not None else []
        fonts_list = list(styles_root.find(f"{{{NS_MAIN}}}fonts")) if styles_root is not None and styles_root.find(f"{{{NS_MAIN}}}fonts") is not None else []

        def _norm_code(code):
            return re.sub(r"\s+", "", (code or "").upper())

        for r_idx in sorted(rmap.keys()):
            if r_idx < 9:
                continue
            _, cmap = rmap[r_idx]
            c_a = cmap.get("A")
            c_b = cmap.get("B")
            if c_a is None:
                continue
            sa = c_a.attrib.get("s")
            sb = c_b.attrib.get("s") if c_b is not None else None
            b_txt = get_cell_val(c_b, ssm) or ""
            m_code = re.search(r"\(([^()]+)\)\s*$", b_txt.strip())
            if m_code:
                nc = _norm_code(m_code.group(1))
                if sa:
                    orig_tab_style_a[nc] = sa
                if sb:
                    orig_tab_style_b[nc] = sb
            if sa and sa.isdigit() and int(sa) < len(xfs_list):
                xf = xfs_list[int(sa)]
                fid = int(xf.attrib.get("fillId", "0"))
                fontid = int(xf.attrib.get("fontId", "0"))
                pf = fills_list[fid].find(f"{{{NS_MAIN}}}patternFill") if fid < len(fills_list) else None
                pt = pf.attrib.get("patternType") if pf is not None else None
                fg = pf.find(f"{{{NS_MAIN}}}fgColor") if pf is not None else None
                if pt == "solid" and fg is not None:
                    ckey = _color_attrib_key(fg.attrib)
                    if ckey and ckey not in fill_key_to_style:
                        fill_key_to_style[ckey] = sa
                    # Bepaal of dit een licht-achtergrond (zwarte tekst) of donker-achtergrond (witte tekst) sjabloon is
                    fcol = fonts_list[fontid].find(f"{{{NS_MAIN}}}color") if fontid < len(fonts_list) else None
                    is_white_font = False
                    if fcol is not None:
                        if fcol.attrib.get("theme") == "0":
                            is_white_font = True
                        elif (fcol.attrib.get("rgb") or "").upper().endswith("FFFFFF"):
                            is_white_font = True
                    if is_white_font and dark_xf_idx is None:
                        dark_xf_idx = sa
                    elif not is_white_font and light_xf_idx is None:
                        light_xf_idx = sa
                elif get_cell_val(c_a, ssm) and plain_style_a is None:
                    plain_style_a = sa

        if plain_style_a is None:
            plain_style_a = default_style_a

        for r_idx in list(rmap.keys()):
            if r_idx >= 9:
                sheet_data.remove(rmap[r_idx][0])
        for idx, t_name in enumerate(active_tabs, start=1):
            r_num = 7 + idx * 2
            r_el = ET.SubElement(sheet_data, f"{{{NS_MAIN}}}row", {"r": str(r_num), "spans": "1:9"})
            c_a = ET.SubElement(r_el, f"{{{NS_MAIN}}}c", {"r": f"A{r_num}"})
            nc = _norm_code(t_name)
            if sheet_tab_colors is not None and t_name in sheet_tab_colors:
                tab_col = sheet_tab_colors[t_name]
                row_style_a = _ensure_welkom_fill_style(
                    tab_col, fill_key_to_style, plain_style_a, light_xf_idx, dark_xf_idx, styles_ctx
                )
            else:
                row_style_a = orig_tab_style_a.get(nc, default_style_a)
            if row_style_a:
                c_a.set("s", row_style_a)
            set_cell_string(c_a, f"Tabblad {idx}", ssm)
            c_b = ET.SubElement(r_el, f"{{{NS_MAIN}}}c", {"r": f"B{r_num}"})
            row_style_b = orig_tab_style_b.get(nc, default_style_b)
            if row_style_b:
                c_b.set("s", row_style_b)
            set_cell_string(c_b, ALL_TAB_LABELS.get(t_name, t_name), ssm)
        return

    if 5 in rmap:
        if "C" in rmap[5][1] and get_cell_val(rmap[5][1]["C"], ssm) in ("BRON ROOD", klantnaam):
            set_cell_string(rmap[5][1]["C"], klantnaam, ssm)
        elif "B" in rmap[5][1] and get_cell_val(rmap[5][1]["B"], ssm) in ("BRON ROOD", klantnaam):
            set_cell_string(rmap[5][1]["B"], klantnaam, ssm)

    if sh_name == "RP":
        disc = customer["korting_rp"]
        rp_bruto_map = rp_netto_map.setdefault("_bruto", {})
        if 7 in rmap and "I" in rmap[7][1]:
            set_cell_number(rmap[7][1]["I"], disc)
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= 9 and "H" in cmap and "I" in cmap:
                bruto = get_cell_float(cmap["H"], ssm)
                if bruto is not None:
                    netto = bruto - (bruto * disc)
                    set_cell_number(cmap["I"], netto)
                    rp_netto_map[r_idx] = netto
                    rp_bruto_map[r_idx] = bruto

    elif sh_name in ("RP V 2", "RP V 30", "RP VP 1"):
        disc = customer["korting_rp"]
        rp_bruto_map = rp_netto_map.get("_bruto", {})
        if 7 in rmap and "J" in rmap[7][1]:
            set_cell_number(rmap[7][1]["J"], disc)
        for r_idx in sorted(k for k in rmap.keys() if k >= 9):
            _, cmap = rmap[r_idx]
            if "H" not in cmap or "J" not in cmap:
                continue
            bruto = None
            f_h = cmap["H"].find(f"{{{NS_MAIN}}}f")
            if f_h is not None and f_h.text:
                m_ref = re.search(r"RP!H(\d+)", f_h.text, re.IGNORECASE)
                if m_ref and int(m_ref.group(1)) in rp_bruto_map:
                    bruto = rp_bruto_map[int(m_ref.group(1))]
            if bruto is None:
                bruto = get_cell_float(cmap["H"], ssm)
            if bruto is None:
                continue
            verpak = get_cell_float(cmap.get("I"), ssm)
            verpak_val = verpak if verpak is not None else 0.0
            set_cell_number(cmap["H"], bruto)
            if "I" in cmap and verpak is not None:
                set_cell_number(cmap["I"], verpak_val)
            netto = bruto * (1.0 - disc) + verpak_val
            set_cell_number(cmap["J"], netto)

    elif sh_name == "SP":
        disc = customer["korting_rp"]
        if 7 in rmap and "G" in rmap[7][1]:
            set_cell_number(rmap[7][1]["G"], disc)
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= 9 and "F" in cmap and "G" in cmap:
                bruto = get_cell_float(cmap["F"], ssm)
                if bruto is not None:
                    set_cell_number(cmap["G"], bruto - (bruto * disc))

    elif sh_name == "RP PRES":
        for r_idx in sorted(k for k in rmap.keys() if k >= 9):
            _, cmap = rmap[r_idx]
            c_f = cmap.get("F")
            if c_f is None:
                continue
            rp_row = None
            surcharge = 0.33
            f_el = c_f.find(f"{{{NS_MAIN}}}f")
            if f_el is not None and f_el.text:
                m_pres = re.search(r"RP!I(\d+)\s*\+\s*([0-9.,]+)", f_el.text, re.IGNORECASE)
                if m_pres:
                    rp_row = int(m_pres.group(1))
                    surcharge = float(m_pres.group(2).replace(",", "."))
            elif get_cell_float(c_f, ssm) is not None and str(get_cell_val(cmap.get("A"), ssm) or "").startswith("P"):
                rp_row = r_idx + 6
            if rp_row is not None and rp_row in rp_netto_map:
                set_cell_number(c_f, rp_netto_map[rp_row] + surcharge)

    elif sh_name == "TOEBEH":
        if not customer["toebeh_palletprijzen"]:
            if 7 in rmap and "J" in rmap[7][1]:
                rmap[7][0].remove(rmap[7][1]["J"])
                del rmap[7][1]["J"]
            for r_idx, (r_el, cmap) in rmap.items():
                for col_del in ("I", "J"):
                    if col_del in cmap:
                        r_el.remove(cmap[col_del])
                        del cmap[col_del]
                if "K" in cmap:
                    c_k = cmap["K"]
                    c_k.set("r", f"I{r_idx}")
                    cmap["I"] = c_k
                    del cmap["K"]
                for col_extra in ("L", "M", "N"):
                    if col_extra in cmap:
                        r_el.remove(cmap[col_extra])
                        del cmap[col_extra]
            for mc in sh_root.findall(f".//{{{NS_MAIN}}}mergeCell"):
                ref = mc.attrib.get("ref", "")
                if re.search(r":K\d+$", ref):
                    mc.set("ref", re.sub(r":K(\d+)$", r":I\1", ref))

    elif sh_name in ("VPI", "VPZ", "VPUS"):
        price_col = "I" if sh_name == "VPUS" else "F"
        vpi_disc = customer["korting_vpi"] if sh_name in ("VPI", "VPZ") else 0.0
        sorted_rows = sorted(r for r in rmap.keys() if r >= 8)

        def _norm_oms(val):
            return re.sub(r"[\s*]+", " ", str(val or "").upper()).strip()

        for r_idx in sorted_rows:
            _, cmap = rmap[r_idx]
            cfg = str(get_cell_val(cmap.get("B"), ssm) or "").strip().upper()
            if customer["geen_meerkost_7016"] and cfg == "RAL 7016":
                art_nr = get_cell_val(cmap.get("A"), ssm)
                oms_cur = _norm_oms(get_cell_val(cmap.get("C"), ssm))
                if (r_idx + 1) in rmap:
                    next_cmap = rmap[r_idx + 1][1]
                    next_cfg = str(get_cell_val(next_cmap.get("B"), ssm) or "").strip().upper()
                    next_oms = _norm_oms(get_cell_val(next_cmap.get("C"), ssm))
                    same_item = (get_cell_val(next_cmap.get("A"), ssm) == art_nr) and (
                        not oms_cur or not next_oms or oms_cur == next_oms
                    )
                    if same_item and next_cfg in ("RAL 6005", "RAL 9005") and price_col in next_cmap:
                        p_6005 = get_cell_float(next_cmap[price_col], ssm)
                        if p_6005 is not None and price_col in cmap:
                            set_cell_number(cmap[price_col], p_6005)
            if vpi_disc != 0.0 and price_col in cmap:
                p = get_cell_float(cmap[price_col], ssm)
                if p is not None:
                    set_cell_number(cmap[price_col], p * (1.0 - vpi_disc))

    elif sh_name == "VPUB":
        vpub_rows = sorted(r for r in rmap.keys() if r >= 12)
        for r_idx in vpub_rows:
            _, cmap = rmap[r_idx]
            if customer["special_vpu"] and "S" in cmap and "F" in cmap:
                spec_p = get_cell_float(cmap["S"], ssm)
                if spec_p is not None:
                    set_cell_number(cmap["F"], spec_p)
        if customer["geen_meerkost_7016"]:
            for r_idx in vpub_rows:
                if (r_idx + 1) in rmap:
                    _, cmap = rmap[r_idx]
                    _, next_cmap = rmap[r_idx + 1]
                    cfg = str(get_cell_val(cmap.get("B"), ssm) or "").strip().upper()
                    next_cfg = str(get_cell_val(next_cmap.get("B"), ssm) or "").strip().upper()
                    oms_cur = re.sub(r"[\s*]+", " ", str(get_cell_val(cmap.get("C"), ssm) or "").upper()).strip()
                    next_oms = re.sub(r"[\s*]+", " ", str(get_cell_val(next_cmap.get("C"), ssm) or "").upper()).strip()
                    if cfg == "RAL 7016" and next_cfg in ("RAL 6005", "RAL 9005") and (not oms_cur or oms_cur == next_oms):
                        p_6005 = get_cell_float(next_cmap.get("F"), ssm)
                        if p_6005 is not None and "F" in cmap:
                            set_cell_number(cmap["F"], p_6005)

    elif sh_name == "MEHA GP":
        mode = customer["meha_mode"]
        if mode in ("LENAERS", "LMDP"):
            src_col = "M" if mode == "LENAERS" else "N"
            if 9 in rmap:
                for col_k, c_el in rmap[9][1].items():
                    if str(get_cell_val(c_el, ssm) or "").strip().upper() == mode:
                        src_col = col_k
                        break
            for r_idx in sorted(r for r in rmap.keys() if r >= 10):
                _, cmap = rmap[r_idx]
                spec_p = get_cell_float(cmap.get(src_col), ssm)
                if spec_p is not None and "H" in cmap:
                    # Enkel kolom H (=/> 2 pallets) krijgt de speciale prijs; F (< 1 palet) en G (=1 palet) blijven standaard
                    set_cell_number(cmap["H"], spec_p)
        last_content_row = max(
            (
                r_idx
                for r_idx, (_, cmap) in rmap.items()
                if any(str(get_cell_val(c_el, ssm) or "").strip() != "" for k, c_el in cmap.items() if k in ("A", "B", "C", "D"))
            ),
            default=45,
        )
        sheet_data = sh_root.find(f"{{{NS_MAIN}}}sheetData")
        for r_idx in list(rmap.keys()):
            if r_idx > last_content_row:
                sheet_data.remove(rmap[r_idx][0])
                del rmap[r_idx]

    elif sh_name == "VDM BAND":
        stuk_disc = customer["korting_band_stuk"]
        pal_disc = customer["korting_band_pallet"]
        if 8 in rmap and "H" in rmap[8][1]:
            if customer["band_op_aanvraag"]:
                set_cell_string(rmap[8][1]["H"], "Op aanvraag", ssm)
            else:
                set_cell_number(rmap[8][1]["H"], pal_disc)
        for r_idx in sorted(r for r in rmap.keys() if r >= 10):
            _, cmap = rmap[r_idx]
            if "F" in cmap:
                base_f = get_cell_float(cmap["F"], ssm)
                if base_f is not None:
                    if customer["band_op_aanvraag"]:
                        set_cell_string(cmap["F"], "Op aanvraag", ssm)
                        if "H" in cmap and get_cell_float(cmap.get("G"), ssm) is not None:
                            set_cell_string(cmap["H"], "Op aanvraag", ssm)
                    else:
                        if stuk_disc > 0:
                            set_cell_number(cmap["F"], base_f * (1.0 - stuk_disc))
                        if "H" in cmap and get_cell_float(cmap.get("G"), ssm) is not None:
                            set_cell_number(cmap["H"], base_f * (1.0 - pal_disc))

    elif sh_name == "BPH":
        bph_disc = customer["korting_bph_pallet"]
        op_toeslag = customer["toeslag_op"]
        if 7 in rmap and "J" in rmap[7][1]:
            set_cell_number(rmap[7][1]["J"], bph_disc)
        for r_idx in sorted(r for r in rmap.keys() if r >= 9):
            _, cmap = rmap[r_idx]
            doos_h = get_cell_float(cmap.get("H"), ssm)
            if doos_h is not None:
                set_cell_number(cmap["H"], doos_h)
                if "F" in cmap and get_cell_float(cmap.get("E"), ssm) is not None:
                    set_cell_number(cmap["F"], doos_h * (1.0 + op_toeslag))
                if "J" in cmap and get_cell_float(cmap.get("I"), ssm) is not None:
                    set_cell_number(cmap["J"], doos_h * (1.0 - bph_disc))

    elif sh_name == "MAGNELUS":
        d1 = customer["korting_ep_lt10"]
        if 9 in rmap and "F" in rmap[9][1]:
            set_cell_number(rmap[9][1]["F"], d1)
        toebeh_title_row = None
        for r_idx in sorted(rmap.keys()):
            a_txt = str(get_cell_val(rmap[r_idx][1].get("A"), ssm) or "").strip().upper()
            if "MAGNELUS TOEBEHOREN" in a_txt:
                toebeh_title_row = r_idx
                break
        if toebeh_title_row is not None and "F" in rmap[toebeh_title_row][1]:
            set_cell_number(rmap[toebeh_title_row][1]["F"], d1)

        for r_idx in sorted(r for r in rmap.keys() if r >= 11):
            if toebeh_title_row is not None and r_idx in (toebeh_title_row, toebeh_title_row + 1):
                continue
            _, cmap = rmap[r_idx]
            if "E" not in cmap:
                continue
            bruto = get_cell_float(cmap["E"], ssm)
            if bruto is not None:
                set_cell_number(cmap["E"], bruto)
                if "G" in cmap:
                    if toebeh_title_row is not None and r_idx > toebeh_title_row + 1:
                        qty = get_cell_float(cmap.get("F"), ssm) or 1.0
                        set_cell_number(cmap["G"], (bruto * (1.0 - d1)) * qty)
                    else:
                        set_cell_number(cmap["G"], bruto * (1.0 - d1))

    elif sh_name in ("EP", "DP"):
        d1 = customer["korting_ep_lt10"]
        d10 = customer["korting_ep_ge10"]
        if 9 in rmap:
            if "F" in rmap[9][1]:
                set_cell_number(rmap[9][1]["F"], d1)
            if "H" in rmap[9][1]:
                set_cell_number(rmap[9][1]["H"], d10)
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= 11 and "E" in cmap:
                bruto = get_cell_float(cmap["E"], ssm)
                if bruto is not None:
                    if "G" in cmap:
                        set_cell_number(cmap["G"], bruto * (1.0 - d1))
                    if "I" in cmap:
                        set_cell_number(cmap["I"], bruto * (1.0 - d10))

    elif sh_name in ("EPDS", "DPDS"):
        d1 = customer["korting_ep_lt10"]
        d10 = customer["korting_ep_ge10"]
        disc_row = 10 if sh_name == "EPDS" else 9
        start_row = 12 if sh_name == "EPDS" else 11
        if disc_row in rmap:
            if "F" in rmap[disc_row][1]:
                set_cell_number(rmap[disc_row][1]["F"], d1)
            if "G" in rmap[disc_row][1]:
                set_cell_number(rmap[disc_row][1]["G"], d10)
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= start_row and "E" in cmap:
                bruto = get_cell_float(cmap["E"], ssm)
                if bruto is not None:
                    if "F" in cmap:
                        set_cell_number(cmap["F"], bruto * (1.0 - d1))
                    if "G" in cmap:
                        set_cell_number(cmap["G"], bruto * (1.0 - d10))

    elif sh_name in ("PK", "PK DS", "SLOTEN"):
        d1 = customer["korting_ep_lt10"]
        d10 = customer["korting_ep_ge10"]
        if 7 in rmap:
            if "G" in rmap[7][1]:
                set_cell_number(rmap[7][1]["G"], d1)
            if "I" in rmap[7][1]:
                set_cell_number(rmap[7][1]["I"], d10)
        if sh_name in ("PK", "PK DS") and 3 in rmap:
            sh_root.find(f"{{{NS_MAIN}}}sheetData").remove(rmap[3][0])
            del rmap[3]
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= 9 and "F" in cmap:
                bruto = get_cell_float(cmap["F"], ssm)
                if bruto is not None:
                    if "H" in cmap:
                        set_cell_number(cmap["H"], bruto * (1.0 - d1))
                    if "J" in cmap:
                        set_cell_number(cmap["J"], bruto * (1.0 - d10))

    elif sh_name == "PP SETS":
        d1 = customer["korting_ep_lt10"]
        d10 = customer["korting_ep_ge10"]
        if 7 in rmap:
            if "H" in rmap[7][1]:
                set_cell_number(rmap[7][1]["H"], d1)
            if "J" in rmap[7][1]:
                set_cell_number(rmap[7][1]["J"], d10)
        for r_idx, (_, cmap) in rmap.items():
            if r_idx >= 9 and "G" in cmap:
                bruto = get_cell_float(cmap["G"], ssm)
                if bruto is not None:
                    if "I" in cmap:
                        set_cell_number(cmap["I"], bruto * (1.0 - d1))
                    if "K" in cmap:
                        set_cell_number(cmap["K"], bruto * (1.0 - d10))

    cols_to_strip = INTERNAL_COLS_TO_STRIP.get(sh_name, set())
    if cols_to_strip:
        for r_idx, (r_el, cmap) in rmap.items():
            for c_del in list(cols_to_strip):
                if c_del in cmap:
                    r_el.remove(cmap[c_del])
                    del cmap[c_del]
        merge_parent = sh_root.find(f"{{{NS_MAIN}}}mergeCells")
        if merge_parent is not None:
            for mc in list(merge_parent.findall(f"{{{NS_MAIN}}}mergeCell")):
                ref = mc.attrib.get("ref", "")
                parts = ref.split(":")
                if any(split_cell_ref(p)[0] in cols_to_strip for p in parts):
                    merge_parent.remove(mc)
            remaining_merges = merge_parent.findall(f"{{{NS_MAIN}}}mergeCell")
            if len(remaining_merges) == 0:
                sh_root.remove(merge_parent)
            else:
                merge_parent.set("count", str(len(remaining_merges)))

    max_c_idx = 1
    max_r_idx = 1
    for r_el in sh_root.findall(f".//{{{NS_MAIN}}}row"):
        ri = int(r_el.attrib.get("r", "1"))
        if ri > max_r_idx:
            max_r_idx = ri
        for c_el in r_el.findall(f"{{{NS_MAIN}}}c"):
            c_let, _ = split_cell_ref(c_el.attrib.get("r", ""))
            if c_let:
                ci = col_to_idx(c_let)
                if ci > max_c_idx:
                    max_c_idx = ci

    dim_el = sh_root.find(f"{{{NS_MAIN}}}dimension")
    if dim_el is not None:
        dim_el.set("ref", f"A1:{idx_to_col(max_c_idx)}{max_r_idx}")

    cols_el = sh_root.find(f"{{{NS_MAIN}}}cols")
    if cols_el is not None:
        strip_indices = {col_to_idx(c) for c in cols_to_strip}
        for col_el in list(cols_el.findall(f"{{{NS_MAIN}}}col")):
            if col_el.attrib.get("hidden") in ("1", "true"):
                cols_el.remove(col_el)
                continue
            try:
                c_min = int(col_el.attrib.get("min", "1"))
                c_max = int(col_el.attrib.get("max", "1"))
                if strip_indices and all(ci in strip_indices for ci in range(c_min, c_max + 1)):
                    cols_el.remove(col_el)
                elif c_min <= max_c_idx < c_max:
                    col_el.set("max", str(max_c_idx))
            except ValueError:
                pass
        if len(cols_el.findall(f"{{{NS_MAIN}}}col")) == 0:
            sh_root.remove(cols_el)

    for f_parent in sh_root.findall(f".//{{{NS_MAIN}}}c"):
        f_el = f_parent.find(f"{{{NS_MAIN}}}f")
        if f_el is not None:
            f_parent.remove(f_el)
            if "cm" in f_parent.attrib:
                del f_parent.attrib["cm"]
            if f_parent.attrib.get("t") == "str":
                v_el = f_parent.find(f"{{{NS_MAIN}}}v")
                if v_el is not None and v_el.text is not None:
                    f_parent.set("t", "s")
                    v_el.text = str(ssm.get_or_add(v_el.text))
                else:
                    del f_parent.attrib["t"]
        # Zet oningevulde formulefouten (zoals #VALUE! op nieuwe artikelen) veilig om naar 'Op aanvraag'
        ctype_now = f_parent.attrib.get("t", "")
        v_now = str(get_cell_val(f_parent, ssm) or "").strip()
        if ctype_now == "e" or v_now.startswith(("#VALUE!", "#REF!", "#NAME?", "#DIV/0!", "#N/A")):
            set_cell_string(f_parent, "Op aanvraag", ssm)


def generate_customer_workbook(customer, bron_path=None, out_dir=None, settings=None):
    if settings is None:
        settings = load_campaign_settings()
    dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))

    if bron_path is None:
        lang_file = settings.get("bron_fr" if customer.get("taal") == "FR" else "bron_nl", "Art. Prijzen_BRON_20260601.xlsx")
        candidate = os.path.join(RAW_DIR, lang_file)
        bron_path = candidate if os.path.exists(candidate) else BRON_NL_PATH

    if out_dir is None:
        out_dir = os.path.join(OUT_DIR, "01_Prijslijsten_Klanten")
    os.makedirs(out_dir, exist_ok=True)

    safe_klant = re.sub(r'[\\/*?:"<>|]', "_", customer["klantnaam"]).strip()
    lang_tag = "_FRANS" if customer.get("taal") == "FR" else ""
    out_filename = f"Art. Prijzen_{safe_klant}{lang_tag}_{dvars['datum_code']}.xlsx"
    out_path = os.path.join(out_dir, out_filename)

    allowed_sheets = ["Welkom"] + [t for t in customer["tabbladen"] if t != "Welkom"]

    with zipfile.ZipFile(bron_path, "r") as zin:
        ssm = SharedStringsManager(zin.read("xl/sharedStrings.xml"))
        wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        ct_root = ET.fromstring(zin.read("[Content_Types].xml"))

        for ac in list(wb_root.findall("{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent")):
            wb_root.remove(ac)
        for ext_refs in list(wb_root.findall(f"{{{NS_MAIN}}}externalReferences")):
            wb_root.remove(ext_refs)

        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}

        sheets_el = wb_root.find(f"{{{NS_MAIN}}}sheets")
        kept_sheet_targets = set()
        kept_rids = set()
        old_idx_to_new_idx = {}
        kept_sheet_names = []

        all_sheet_els = list(sheets_el.findall(f"{{{NS_MAIN}}}sheet"))
        for old_idx, sh_el in enumerate(all_sheet_els):
            name = sh_el.attrib.get("name")
            rid = sh_el.attrib.get(f"{{{NS_REL}}}id")
            if name in allowed_sheets:
                new_idx = len(kept_sheet_names)
                old_idx_to_new_idx[old_idx] = new_idx
                kept_sheet_names.append(name)
                kept_rids.add(rid)
                kept_sheet_targets.add("xl/" + rid_to_target[rid].lstrip("/"))
            else:
                sheets_el.remove(sh_el)

        for bv in wb_root.findall(f".//{{{NS_MAIN}}}workbookView"):
            bv.set("activeTab", "0")

        def_names_el = wb_root.find(f"{{{NS_MAIN}}}definedNames")
        if def_names_el is not None:
            for dn in list(def_names_el.findall(f"{{{NS_MAIN}}}definedName")):
                lsid = dn.attrib.get("localSheetId")
                if lsid is not None and lsid.isdigit():
                    old_i = int(lsid)
                    if old_i in old_idx_to_new_idx:
                        dn.set("localSheetId", str(old_idx_to_new_idx[old_i]))
                        if dn.text and "TOEBEH!" in dn.text and not customer["toebeh_palletprijzen"]:
                            dn.text = dn.text.replace("$K$", "$I$")
                    else:
                        def_names_el.remove(dn)
            if len(def_names_el.findall(f"{{{NS_MAIN}}}definedName")) == 0:
                wb_root.remove(def_names_el)

        for rel in list(rels_root):
            rid = rel.attrib.get("Id")
            rtype = rel.attrib.get("Type", "")
            if "externalLink" in rtype or "calcChain" in rtype:
                rels_root.remove(rel)
            elif "worksheet" in rtype and rid not in kept_rids:
                rels_root.remove(rel)

        for ov in list(ct_root.findall(f"{{{NS_CT}}}Override")):
            pn = ov.attrib.get("PartName", "").lstrip("/")
            if "externalLink" in pn or "calcChain" in pn:
                ct_root.remove(ov)
            elif pn.startswith("xl/worksheets/sheet") and pn not in kept_sheet_targets:
                ct_root.remove(ov)

        styles_ctx = {"root": ET.fromstring(zin.read("xl/styles.xml")), "modified": False} if "xl/styles.xml" in zin.namelist() else None
        modified_sheets_bytes = {}
        rp_netto_map = {}

        sheet_order = sorted(
            [(sh_el.attrib.get("name"), "xl/" + rid_to_target[sh_el.attrib.get(f"{{{NS_REL}}}id")].lstrip("/"))
             for sh_el in sheets_el.findall(f"{{{NS_MAIN}}}sheet")],
            key=lambda x: (0 if x[0] == "RP" else (2 if x[0] == "Welkom" else 1)),
        )

        # Lees vooraf de tabbladkleuren (<sheetPr><tabColor>) van elk behouden tabblad uit
        parsed_sheets = {}
        sheet_tab_colors = {}
        for sh_name, target_path in sheet_order:
            sh_root = ET.fromstring(zin.read(target_path))
            parsed_sheets[target_path] = sh_root
            tc_el = sh_root.find(f"{{{NS_MAIN}}}sheetPr/{{{NS_MAIN}}}tabColor")
            sheet_tab_colors[sh_name] = dict(tc_el.attrib) if tc_el is not None else None

        ordered_tabs = [n for n in kept_sheet_names if n != "Welkom"]
        total_shared_refs = 0
        for sh_name, target_path in sheet_order:
            sh_root = parsed_sheets[target_path]
            apply_customer_to_sheet(
                sh_name, sh_root, customer, ssm, rp_netto_map, settings=settings,
                sheet_tab_colors=sheet_tab_colors, styles_ctx=styles_ctx, ordered_tabs=ordered_tabs,
            )
            for c_el in sh_root.iter(f"{{{NS_MAIN}}}c"):
                if c_el.attrib.get("t") == "s":
                    total_shared_refs += 1
            modified_sheets_bytes[target_path] = serialize_ooxml_part(sh_root)

        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                fn = item.filename
                if fn.startswith("xl/externalLinks/") or fn == "xl/calcChain.xml":
                    continue
                if fn.startswith("xl/worksheets/sheet") and fn not in kept_sheet_targets:
                    continue
                if fn.startswith("xl/worksheets/_rels/sheet"):
                    base_sheet = fn.replace("xl/worksheets/_rels/", "xl/worksheets/").replace(".rels", "")
                    if base_sheet not in kept_sheet_targets:
                        continue
                if fn == "xl/workbook.xml":
                    zout.writestr(fn, serialize_ooxml_part(wb_root))
                elif fn == "xl/_rels/workbook.xml.rels":
                    zout.writestr(fn, serialize_ooxml_part(rels_root, default_ns=NS_PKG_REL))
                elif fn == "[Content_Types].xml":
                    zout.writestr(fn, serialize_ooxml_part(ct_root, default_ns=NS_CT))
                elif fn == "xl/sharedStrings.xml":
                    zout.writestr(fn, ssm.to_bytes(total_refs=total_shared_refs))
                elif fn == "xl/styles.xml" and styles_ctx is not None and styles_ctx["modified"]:
                    zout.writestr(fn, serialize_ooxml_part(styles_ctx["root"]))
                elif fn in modified_sheets_bytes:
                    zout.writestr(fn, modified_sheets_bytes[fn])
                else:
                    zout.writestr(fn, zin.read(fn))

    return out_path


# ==============================================================================
# E-MAIL GENERATOR (.EML MET MARKDOWN TEMPLATE, LOGO & BIJLAGE)
# ==============================================================================

def _detect_image_subtype(raw_bytes, filename=""):
    """Bepaal betrouwbaar het afbeeldingstype (png, jpeg, gif, webp) uit magic bytes of extensie."""
    if raw_bytes.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if raw_bytes.startswith(b"\xff\xd8\xff"):
        return "jpeg"
    if raw_bytes.startswith((b"GIF87a", b"GIF89a")):
        return "gif"
    if len(raw_bytes) >= 12 and raw_bytes[:4] == b"RIFF" and raw_bytes[8:12] == b"WEBP":
        return "webp"
    ext = os.path.splitext(filename or "")[1].lower().lstrip(".")
    if ext in ("jpg", "jpeg"):
        return "jpeg"
    if ext in ("png", "gif", "webp"):
        return ext
    return None


def get_active_mail_logo(settings=None):
    """Geeft de actieve mail-afbeelding terug (aangepaste afbeelding in confidential/data/ of standaard vdm_logo.png)."""
    if settings is None:
        settings = load_campaign_settings()
    try:
        width = max(60, min(800, int(settings.get("mail_logo_width") or 215)))
    except Exception:
        width = 215

    custom_fn = str(settings.get("mail_logo_file") or "").strip()
    if custom_fn:
        custom_path = os.path.join(DATA_DIR, os.path.basename(custom_fn))
        if os.path.exists(custom_path):
            with open(custom_path, "rb") as f:
                raw = f.read()
            subtype = _detect_image_subtype(raw, custom_fn) or "png"
            ext = "jpg" if subtype == "jpeg" else subtype
            return {
                "bytes": raw,
                "subtype": subtype,
                "mime": f"image/{subtype}",
                "filename": os.path.basename(custom_fn),
                "cid_filename": f"mail_image.{ext}",
                "is_custom": True,
                "width": width,
            }

    if os.path.exists(LOGO_PATH):
        with open(LOGO_PATH, "rb") as f:
            raw = f.read()
        return {
            "bytes": raw,
            "subtype": "png",
            "mime": "image/png",
            "filename": "vdm_logo.png",
            "cid_filename": "image001.png",
            "is_custom": False,
            "width": width,
        }

    return {
        "bytes": b"",
        "subtype": "png",
        "mime": "image/png",
        "filename": "",
        "cid_filename": "image001.png",
        "is_custom": False,
        "width": width,
    }


def save_custom_mail_logo(filename, raw_bytes, width=None):
    """Slaat een eigen afbeelding (bv. kerstlogo / feestdagenbanner) veilig op in confidential/data/."""
    subtype = _detect_image_subtype(raw_bytes, filename)
    if not subtype:
        raise ValueError("Ongeldig afbeeldingsformaat. Gebruik een PNG, JPG, GIF of WebP bestand.")

    os.makedirs(DATA_DIR, exist_ok=True)
    settings = load_campaign_settings()

    old_fn = str(settings.get("mail_logo_file") or "").strip()
    if old_fn:
        old_path = os.path.join(DATA_DIR, os.path.basename(old_fn))
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
            except OSError:
                pass

    base_name = re.sub(r"[^A-Za-z0-9_.-]+", "_", os.path.basename(filename or f"custom_logo.{subtype}")).strip("_")
    if not base_name:
        base_name = f"custom_logo.{subtype}"
    stored_fn = f"mail_logo_{base_name}"
    dest = os.path.join(DATA_DIR, stored_fn)
    with open(dest, "wb") as f:
        f.write(raw_bytes)

    settings["mail_logo_file"] = stored_fn
    if width is not None:
        try:
            settings["mail_logo_width"] = max(60, min(800, int(width)))
        except Exception:
            pass
    save_campaign_settings(settings)
    return get_active_mail_logo(settings), settings


def reset_custom_mail_logo():
    """Herstelt het standaard Vandermaesen logo en standaard breedte (215px)."""
    settings = load_campaign_settings()
    old_fn = str(settings.get("mail_logo_file") or "").strip()
    if old_fn:
        old_path = os.path.join(DATA_DIR, os.path.basename(old_fn))
        if os.path.exists(old_path):
            try:
                os.remove(old_path)
            except OSError:
                pass
    settings["mail_logo_file"] = ""
    settings["mail_logo_width"] = 215
    save_campaign_settings(settings)
    return get_active_mail_logo(settings), settings


def get_vdm_logo_bytes():
    return get_active_mail_logo()["bytes"]


def generate_customer_eml(customer, xlsx_path, out_dir=None, settings=None):
    """Genereert een .eml bestand op basis van de gekozen Markdown template + variabele datums + slimme aanspreking."""
    if settings is None:
        settings = load_campaign_settings()
    dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))

    if out_dir is None:
        out_dir = os.path.join(OUT_DIR, "02_Outlook_Conceptmails")
    os.makedirs(out_dir, exist_ok=True)

    safe_klant = re.sub(r'[\\/*?:"<>|]', "_", customer["klantnaam"]).strip()
    eml_path = os.path.join(out_dir, f"Mail_{safe_klant}_{dvars['datum_code']}.eml")

    xlsx_filename = os.path.basename(xlsx_path)
    subj, html_body, plain_body = render_customer_mail_content(customer, xlsx_filename, settings=settings)

    clean_klantnaam = re.sub(
        r"\s*\((?:STANDAARD_ROOD|CATEGORIE_BLAUW|SPECIALS|INACTIEF|SPORADISCH|STOPGEZET)\)\s*$",
        "",
        customer["klantnaam"],
    )
    msg = EmailMessage()
    msg["From"] = formataddr(("Nick Cuppers", "Nick@vandermaesen-nv.com"))
    email_list = parse_email_list(customer.get("email", ""))
    if not email_list:
        fallback_addr = f"info@{re.sub(r'[^a-z0-9]', '', clean_klantnaam.lower())}.be"
        msg["To"] = formataddr((clean_klantnaam, fallback_addr))
    elif len(email_list) == 1:
        msg["To"] = formataddr((clean_klantnaam, email_list[0]))
    else:
        persons = split_contact_persons(customer.get("contactpersoon", ""))
        if len(persons) == len(email_list):
            msg["To"] = ", ".join(formataddr((p, addr)) for p, addr in zip(persons, email_list))
        else:
            first_part = formataddr((clean_klantnaam, email_list[0]))
            rest_parts = ", ".join(email_list[1:])
            msg["To"] = f"{first_part}, {rest_parts}"
    msg["Date"] = formatdate(localtime=True)
    msg["Subject"] = subj
    msg["X-Unsent"] = "1"

    msg.set_content(plain_body)
    msg.add_alternative(html_body, subtype="html")

    logo = get_active_mail_logo(settings)
    if logo["bytes"]:
        msg.get_payload()[1].add_related(
            logo["bytes"],
            maintype="image",
            subtype=logo["subtype"],
            cid="<vdm_logo_001>",
            filename=logo["cid_filename"],
        )

    with open(xlsx_path, "rb") as f:
        xlsx_data = f.read()
    msg.add_attachment(
        xlsx_data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=xlsx_filename,
    )

    with open(eml_path, "wb") as f:
        f.write(bytes(msg))

    return eml_path


# ==============================================================================
# MICROSOFT DYNAMICS 365 F&O EXPORT & AUTO-UPDATER
# ==============================================================================

D365_TAB_ORDER = [
    "RP", "RP V 2", "RP V 30", "RP VP 1", "SP", "TOEBEH", "DS 2D", "PREST 3D",
    "VPI", "VPZ", "VPUS", "VPUB", "VP + VOET", "SKP", "VDM GP", "VLP GP",
    "MEHA GP", "VDM BAND", "BPH", "EP", "DP", "EPDS", "DPDS", "MAGNELUS",
    "VPB", "RP SCHETS", "RP PRES", "PK", "PK DS", "PP SETS", "SLOTEN",
]


def map_d365fo_config(cfg_raw, sh_name, art_nr):
    """Vertaalt bronfile-configuratie naar de exacte Microsoft Dynamics 365 F&O variantcode."""
    cfg = str(cfg_raw or "").strip()
    if not cfg or cfg == "0":
        return ""
    up = cfg.upper()
    if up == "RAL 9005":
        # Niet-gepoedercoate artikelen (VDM BAND & Spuitbus P102272) behouden exact 'RAL 9005'
        if sh_name == "VDM BAND" or art_nr == "P102272":
            return "RAL 9005"
        return "RAL 9005B"
    if up == "RAL 7016 STR":
        return "RAL 7016M" if sh_name == "MEHA GP" else "RAL 7016S"
    if up == "RAL 9005 STR":
        return "RAL 9005M" if sh_name == "MEHA GP" else "RAL 9005S"
    return cfg


def generate_dynamics_fo_export(customers=None, bron_path=None, out_dir=None, settings=None):
    """
    Genereert de kant-en-klare Microsoft Dynamics 365 F&O import-Excel met 3 tabbladen:
      1. 1_D365FO_Importlijst    — Uitgeklapte F&O importlijst per staffel (Art nr | Configuratie | Hoev vanaf | Bruto prijs | Omschrijving)
      2. 2_Brutoprijzen_Staffels — Overzichtstabel per artikel (Stukprijs / Vol pak / Staffel 1 / Staffel 2) als harde waarden
      3. 3_D365FO_Klantkortingen — Overzicht van alle klantkortingen (Trade Agreements / kortingsgroepen)
    """
    if settings is None:
        settings = load_campaign_settings()
    dvars = get_date_variables(settings.get("ingangsdatum_iso", "2026-06-01"))
    bdat_iso = dvars["ingangsdatum_iso"]
    bdat_eu = dvars["ingangsdatum_ddmmyyyy"]

    if bron_path is None:
        nl_file = settings.get("bron_nl", "Art. Prijzen_BRON_20260601.xlsx")
        candidate = os.path.join(RAW_DIR, nl_file)
        bron_path = candidate if os.path.exists(candidate) else BRON_NL_PATH

    if customers is None:
        customers = [c for c in load_config_json() if c.get("actief")]
    if out_dir is None:
        out_dir = os.path.join(OUT_DIR, "03_Dynamics_FO_Export")
    os.makedirs(out_dir, exist_ok=True)

    # 1. Klantkortingen voor Dynamics 365 F&O (Trade Agreements overzicht)
    disc_rows = [[
        "AccountCode",
        "AccountRelation (Klantnr)",
        "Klantnaam",
        "ItemCode",
        "ItemRelation (Kortingsgroep)",
        "QuantityAmountFrom",
        "Percent1 (Korting %)",
        "FromDate",
        "Opmerking",
    ]]
    for c in customers:
        knr = c["klantnr"] or "ONTBREEKT"
        knaam = c["klantnaam"]
        if c["korting_rp"] != 0:
            for grp in ("RP", "SP"):
                if grp in c["tabbladen"]:
                    disc_rows.append(["Table", knr, knaam, "Group", grp, 1, round(c["korting_rp"] * 100, 2), bdat_iso, c["korting_rp_note"]])
        if c["korting_vpi"] != 0:
            for grp in ("VPI", "VPZ"):
                if grp in c["tabbladen"]:
                    disc_rows.append(["Table", knr, knaam, "Group", grp, 1, round(c["korting_vpi"] * 100, 2), bdat_iso, c.get("korting_vpi_note", "")])
        if "VDM BAND" in c["tabbladen"] and not c["band_op_aanvraag"]:
            if c["korting_band_stuk"] > 0:
                disc_rows.append(["Table", knr, knaam, "Group", "VDMBAND", 1, round(c["korting_band_stuk"] * 100, 2), bdat_iso, "Stukkorting"])
            if c["korting_band_pallet"] > 0:
                disc_rows.append(["Table", knr, knaam, "Group", "VDMBAND", 200, round(c["korting_band_pallet"] * 100, 2), bdat_iso, "Volle pallet"])
        if "BPH" in c["tabbladen"] and c["korting_bph_pallet"] > 0:
            disc_rows.append(["Table", knr, knaam, "Group", "BPH", 600, round(c["korting_bph_pallet"] * 100, 2), bdat_iso, "Volle pallet"])
        if c["korting_ep_lt10"] > 0 or c["korting_ep_ge10"] > 0:
            poort_groups = [("EP", "EP", 1, 10), ("DP", "DP", 1, 10), ("EPDS", "EPDS", 1, 10), ("DPDS", "DPDS", 1, 10)]
            if c["pk_apart"] or any(t in c["tabbladen"] for t in ("PK", "PK DS", "PP SETS", "SLOTEN")):
                poort_groups += [("PK", "PK", 1, 10), ("PK DS", "PKDS", 1, 10), ("PP SETS", "PP", 1, 30), ("SLOTEN", "SLOT", 1, 30)]
            for tab_name, grp_code, min1, min2 in poort_groups:
                if tab_name in c["tabbladen"]:
                    disc_rows.append(["Table", knr, knaam, "Group", grp_code, min1, round(c["korting_ep_lt10"] * 100, 2), bdat_iso, f"Afname < {min2}"])
                    disc_rows.append(["Table", knr, knaam, "Group", grp_code, min2, round(c["korting_ep_ge10"] * 100, 2), bdat_iso, f"Afname >= {min2}"])
            if "MAGNELUS" in c["tabbladen"]:
                disc_rows.append(["Table", knr, knaam, "Group", "MAGNELUS", 1, round(c["korting_ep_lt10"] * 100, 2), bdat_iso, "Afname per stuk"])

    # 2. Brutoprijzen + staffels uit bronfile (exacte opbouw zoals Nicks Importlijst prijzen)
    staffel_rows = [[
        "Art nr",
        "Configuratie",
        "Omschrijving",
        "Stukprijs: Hoev vanaf",
        "Stukprijs: Bruto prijs",
        "Vol pak/doos/pallet: Hoev vanaf",
        "Vol pak/doos/pallet: Bruto prijs",
        "Staffel 1: Hoev vanaf",
        "Staffel 1: Bruto prijs",
        "Staffel 2: Hoev vanaf",
        "Staffel 2: Bruto prijs",
    ]]
    d365_import_entries = []
    nog_aanmaken_rows = [[
        "Tabblad",
        "Status Artikelnr",
        "Configuratie (F&O)",
        "Omschrijving",
        "Verpakking / Aantal",
        "Brutoprijs Bron (€)",
    ]]

    with zipfile.ZipFile(bron_path, "r") as z:
        ssm = SharedStringsManager(z.read("xl/sharedStrings.xml"))
        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_root}

        sheet_targets = {}
        for sh_el in wb_root.findall(f".//{{{NS_MAIN}}}sheet"):
            sn = sh_el.attrib.get("name")
            sheet_targets[sn] = "xl/" + rid_to_target[sh_el.attrib.get(f"{{{NS_REL}}}id")].lstrip("/")

        ordered_tabs = [t for t in D365_TAB_ORDER if t in sheet_targets]
        for sn in sheet_targets:
            if sn not in ordered_tabs and sn not in ("Welkom", "MAATP", "RP VERPAKT"):
                ordered_tabs.append(sn)

        for sh_name in ordered_tabs:
            sh_root = ET.fromstring(z.read(sheet_targets[sh_name]))
            rmap = build_row_map(sh_root)

            explicit_unit_keys = set()
            if sh_name in ("DS 2D", "PREST 3D", "VPZ", "VPI", "VPUB"):
                for _r_idx, (_, _cmap) in rmap.items():
                    if _r_idx < 8:
                        continue
                    _art = str(get_cell_val(_cmap.get("A"), ssm) or "").strip()
                    if not re.match(r"^[PE]\d{5,7}$", _art):
                        continue
                    _q = get_cell_float(_cmap.get("E"), ssm)
                    _p = get_cell_float(_cmap.get("F"), ssm)
                    if _q is not None and _p is not None and int(_q) == 1:
                        _cfg = map_d365fo_config(str(get_cell_val(_cmap.get("B"), ssm) or "").strip(), sh_name, _art)
                        explicit_unit_keys.add((_art, _cfg))

            for r_idx in sorted(rmap.keys()):
                if r_idx < 8:
                    continue
                _, cmap = rmap[r_idx]

                if sh_name in ("VDM GP", "VLP GP"):
                    art_nr = str(get_cell_val(cmap.get("B"), ssm) or "").strip()
                    cfg_raw = str(get_cell_val(cmap.get("C"), ssm) or "").strip()
                    oms = str(get_cell_val(cmap.get("D"), ssm) or "").strip()
                else:
                    art_nr = str(get_cell_val(cmap.get("A"), ssm) or "").strip()
                    cfg_raw = str(get_cell_val(cmap.get("B"), ssm) or "").strip()
                    oms = str(get_cell_val(cmap.get("C"), ssm) or "").strip()

                if not re.match(r"^[PE]\d{5,7}$", art_nr):
                    if "aanmaken" in art_nr.lower():
                        # Verzamel werklijst met nog aan te maken F&O-artikelen voor Nick / Bart
                        if sh_name in ("RP V 2", "RP V 30", "RP VP 1"):
                            na_qty = get_cell_float(cmap.get("G"), ssm)
                            p_h = get_cell_float(cmap.get("H"), ssm)
                            p_i = get_cell_float(cmap.get("I"), ssm) or 0.0
                            na_price = round(p_h + p_i, 4) if p_h is not None else ""
                        elif sh_name in ("VDM GP", "VLP GP"):
                            na_qty = get_cell_float(cmap.get("F"), ssm)
                            p_g = get_cell_float(cmap.get("G"), ssm)
                            na_price = round(p_g, 4) if p_g is not None else ""
                        elif sh_name == "VPUS":
                            na_qty = get_cell_float(cmap.get("H"), ssm)
                            p_i = get_cell_float(cmap.get("I"), ssm)
                            na_price = round(p_i, 4) if p_i is not None else ""
                        elif sh_name in ("EP", "DP", "EPDS", "DPDS", "MAGNELUS"):
                            na_qty = get_cell_float(cmap.get("F"), ssm) or 1
                            p_e = get_cell_float(cmap.get("E"), ssm)
                            na_price = round(p_e, 4) if p_e is not None else "Op aanvraag"
                        elif sh_name == "PP SETS":
                            na_qty = get_cell_float(cmap.get("F"), ssm)
                            p_g = get_cell_float(cmap.get("G"), ssm)
                            na_price = round(p_g, 4) if p_g is not None else ""
                        else:
                            na_qty = get_cell_float(cmap.get("E"), ssm)
                            p_f = get_cell_float(cmap.get("F"), ssm)
                            na_price = round(p_f, 4) if p_f is not None else ""
                        nog_aanmaken_rows.append([
                            sh_name,
                            art_nr,
                            map_d365fo_config(cfg_raw, sh_name, art_nr),
                            oms,
                            int(na_qty) if isinstance(na_qty, (int, float)) else "",
                            na_price,
                        ])
                    continue

                # Verzamel tot 4 staffels: [stuk, vol_pak, staffel_1, staffel_2]
                s0 = ("", "")  # Stukprijs
                s1 = ("", "")  # Vol pak/doos/pallet
                s2 = ("", "")  # Staffel 1
                s3 = ("", "")  # Staffel 2

                if sh_name == "RP":
                    q_pak = get_cell_float(cmap.get("G"), ssm)
                    p_pak = get_cell_float(cmap.get("H"), ssm)
                    if q_pak is not None and p_pak is not None:
                        s0 = (1, round(p_pak * 1.05, 6))
                        s1 = (int(q_pak), round(p_pak, 6))
                elif sh_name in ("RP V 2", "RP V 30", "RP VP 1"):
                    q_pak = get_cell_float(cmap.get("G"), ssm)
                    p_h = get_cell_float(cmap.get("H"), ssm)
                    p_i = get_cell_float(cmap.get("I"), ssm) or 0.0
                    if q_pak is not None and p_h is not None:
                        p_tot = p_h + p_i
                        if sh_name != "RP V 30" and int(q_pak) > 1:
                            s0 = (1, round(p_tot * 1.05, 6))
                        s1 = (int(q_pak), round(p_tot, 6))
                elif sh_name == "MAGNELUS":
                    q_m = get_cell_float(cmap.get("F"), ssm) or 1
                    p_m = get_cell_float(cmap.get("E"), ssm)
                    if p_m is not None:
                        s0 = (int(q_m), round(p_m, 6))
                elif sh_name in ("DS 2D", "PREST 3D", "VPZ", "VPI", "VPUB"):
                    q_pak = get_cell_float(cmap.get("E"), ssm)
                    p_pak = get_cell_float(cmap.get("F"), ssm)
                    if q_pak is not None and p_pak is not None:
                        _d365_cfg_peek = map_d365fo_config(cfg_raw, sh_name, art_nr)
                        if int(q_pak) > 1 and (art_nr, _d365_cfg_peek) not in explicit_unit_keys:
                            s0 = (1, round(p_pak * 1.05, 6))
                        s1 = (int(q_pak), round(p_pak, 6))
                elif sh_name in ("SP", "SKP", "VPB", "RP SCHETS", "RP PRES", "PK", "PK DS", "SLOTEN"):
                    q = get_cell_float(cmap.get("E"), ssm)
                    p = get_cell_float(cmap.get("F"), ssm)
                    if q is not None and p is not None:
                        s0 = (int(q), round(p, 6))
                elif sh_name == "VPUS":
                    q = get_cell_float(cmap.get("H"), ssm)
                    p = get_cell_float(cmap.get("I"), ssm)
                    if q is not None and p is not None:
                        s0 = (int(q), round(p, 6))
                elif sh_name in ("TOEBEH", "VP + VOET", "BPH"):
                    p0q, p0p = get_cell_float(cmap.get("E"), ssm), get_cell_float(cmap.get("F"), ssm)
                    p1q, p1p = get_cell_float(cmap.get("G"), ssm), get_cell_float(cmap.get("H"), ssm)
                    p2q, p2p = get_cell_float(cmap.get("I"), ssm), get_cell_float(cmap.get("J"), ssm)
                    if p0q is not None and p0p is not None:
                        s0 = (int(p0q), round(p0p, 6))
                    if p1q is not None and p1p is not None:
                        s1 = (int(p1q), round(p1p, 6))
                    if p2q is not None and p2p is not None:
                        s2 = (int(p2q), round(p2p, 6))
                elif sh_name in ("VDM GP", "VLP GP"):
                    per_pal = get_cell_float(cmap.get("F"), ssm)
                    p1 = get_cell_float(cmap.get("G"), ssm)
                    p3 = get_cell_float(cmap.get("H"), ssm)
                    p5 = get_cell_float(cmap.get("I"), ssm)
                    if per_pal is not None and p1 is not None:
                        if int(per_pal) > 1:
                            s0 = (1, round(p1 * 1.05, 6))
                        s1 = (int(per_pal), round(p1, 6))
                        if p3 is not None:
                            s2 = (int(per_pal * 3), round(p3, 6))
                        if p5 is not None:
                            s3 = (int(per_pal * 5), round(p5, 6))
                elif sh_name == "MEHA GP":
                    per_pal = get_cell_float(cmap.get("E"), ssm)
                    p0 = get_cell_float(cmap.get("F"), ssm)
                    p1 = get_cell_float(cmap.get("G"), ssm)
                    p2 = get_cell_float(cmap.get("H"), ssm)
                    if p0 is not None:
                        s0 = (1, round(p0, 6))
                    if per_pal is not None and p1 is not None:
                        s1 = (int(per_pal), round(p1, 6))
                        if p2 is not None:
                            s2 = (int(per_pal * 2), round(p2, 6))
                elif sh_name == "VDM BAND":
                    q0, p0 = get_cell_float(cmap.get("E"), ssm), get_cell_float(cmap.get("F"), ssm)
                    q1, p1 = get_cell_float(cmap.get("G"), ssm), get_cell_float(cmap.get("H"), ssm)
                    if q0 is not None and p0 is not None:
                        s0 = (int(q0), round(p0, 6))
                    if q1 is not None and p1 is not None:
                        s1 = (int(q1), round(p1, 6))
                elif sh_name in ("EP", "DP"):
                    p = get_cell_float(cmap.get("E"), ssm)
                    if p is None:
                        p = get_cell_float(cmap.get("G"), ssm)
                    if p is not None:
                        s0 = (1, round(p, 6))
                elif sh_name in ("EPDS", "DPDS"):
                    p = get_cell_float(cmap.get("E"), ssm)
                    if p is not None:
                        s0 = (1, round(p, 6))
                elif sh_name == "PP SETS":
                    q = get_cell_float(cmap.get("F"), ssm)
                    p = get_cell_float(cmap.get("G"), ssm)
                    if q is not None and p is not None:
                        s0 = (int(q), round(p, 6))
                else:
                    q = get_cell_float(cmap.get("E"), ssm) or 1
                    p = get_cell_float(cmap.get("F"), ssm)
                    if p is not None:
                        s0 = (int(q), round(p, 6))

                tiers = [t for t in (s0, s1, s2, s3) if t[0] != "" and t[1] != ""]
                if not tiers:
                    continue

                d365_cfg = map_d365fo_config(cfg_raw, sh_name, art_nr)
                staffel_rows.append([
                    art_nr,
                    d365_cfg,
                    oms,
                    s0[0], s0[1],
                    s1[0], s1[1],
                    s2[0], s2[1],
                    s3[0], s3[1],
                ])

                seen_tier = set()
                for q_val, p_val in tiers:
                    tk = (art_nr, d365_cfg, q_val, p_val)
                    if tk in seen_tier:
                        continue
                    seen_tier.add(tk)
                    d365_import_entries.append((art_nr, d365_cfg, q_val, p_val, oms))

    # Sorteer de uitgeklapte F&O importlijst netjes op Art nr, Configuratie, Hoev vanaf (zoals Nicks Blad3)
    d365_import_entries.sort(key=lambda x: (x[0], x[1], x[2]))
    d365_import_rows = [[
        "Art nr",
        "Configuratie",
        "Hoev vanaf",
        "Bruto prijs",
        "Omschrijving",
        "Ingangsdatum",
    ]]
    for art_nr, d365_cfg, q_val, p_val, oms in d365_import_entries:
        d365_import_rows.append([art_nr, d365_cfg, q_val, p_val, oms, bdat_eu])

    out_xlsx = os.path.join(out_dir, f"Dynamics_FO_Importlijst_prijzen_{dvars['datum_code']}.xlsx")
    sheets_out = [
        ("1_D365FO_Importlijst", d365_import_rows),
        ("2_Brutoprijzen_Staffels", staffel_rows),
        ("3_D365FO_Klantkortingen", disc_rows),
    ]
    if len(nog_aanmaken_rows) > 1:
        sheets_out.append(("4_Nog_Aan_Te_Maken_FO", nog_aanmaken_rows))
    build_clean_xlsx_from_rows(sheets_out, out_xlsx)
    return out_xlsx


# Backwards-compatible alias
generate_navision_export = generate_dynamics_fo_export


def audit_workbook_security(xlsx_path):
    with zipfile.ZipFile(xlsx_path, "r") as z:
        ext_links = [f for f in z.namelist() if "externalLink" in f]
        wb_str = z.read("xl/workbook.xml").decode("utf-8", errors="ignore")
        has_abspath = "absPath" in wb_str or "V:\\" in wb_str
        total_formulas = 0
        hidden_cols = 0
        for fn in z.namelist():
            if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
                sh_root = ET.fromstring(z.read(fn))
                total_formulas += len(sh_root.findall(f".//{{{NS_MAIN}}}f"))
                for c in sh_root.findall(f".//{{{NS_MAIN}}}col"):
                    if c.attrib.get("hidden") in ("1", "true"):
                        hidden_cols += 1
        return {
            "bestand": os.path.basename(xlsx_path),
            "externe_koppelingen": len(ext_links),
            "formules": total_formulas,
            "verborgen_kolommen": hidden_cols,
            "lokale_serverpaden": has_abspath,
            "veilig": (len(ext_links) == 0 and total_formulas == 0 and hidden_cols == 0 and not has_abspath),
        }


def _resolve_github_raw_base(base_url, ssl_ctx):
    """Lost een raw.githubusercontent.com/<owner>/<repo>/<branch> URL op naar de actuele commit-SHA (0s CDN-cache)."""
    clean = (base_url or "").rstrip("/")
    m = re.match(r"^https://raw\.githubusercontent\.com/([^/]+)/([^/]+)/([^/]+)$", clean)
    if not m:
        return clean
    owner, repo, branch = m.groups()
    if re.fullmatch(r"[0-9a-fA-F]{40}", branch):
        return clean
    api_url = f"https://api.github.com/repos/{owner}/{repo}/commits/{branch}"
    try:
        req = urllib.request.Request(
            api_url,
            headers={
                "User-Agent": "VDM-Studio-Updater",
                "Accept": "application/vnd.github.sha",
                "Cache-Control": "no-cache",
            },
        )
        with urllib.request.urlopen(req, timeout=4.0, context=ssl_ctx) as resp:
            if resp.status == 200:
                sha = resp.read().decode("utf-8", errors="ignore").strip()
                if re.fullmatch(r"[0-9a-fA-F]{40}", sha):
                    return f"https://raw.githubusercontent.com/{owner}/{repo}/{sha}"
    except Exception:
        pass
    return clean


def check_and_apply_updates():
    """
    Haalt via puur Python (zonder dat Git op Nicks HP EliteBook nodig is)
    de nieuwste versie van de Studio-modules op van GitHub met strikte SSL-verificatie.
    Raakt NOOIT klantdata (confidential/) aan!
    Wordt automatisch overgeslagen in een lokale Git-ontwikkelmap (.git aanwezig)
    of wanneer VDM_NO_UPDATE=1 staat, zodat lokale wijzigingen nooit overschreven worden.
    """
    if os.environ.get("VDM_NO_UPDATE") == "1" or os.path.isdir(os.path.join(BASE_DIR, ".git")):
        return {
            "ok": True,
            "updated": [],
            "message": f"Lokale ontwikkelmap (.git) gedetecteerd — auto-update overgeslagen (v{APP_VERSION}).",
        }
    updated_files = []
    ssl_ctx = ssl.create_default_context()
    raw_base = _resolve_github_raw_base(GITHUB_RAW_BASE_URL, ssl_ctx)
    cache_bust = int(time.time())
    sync_targets = (
        ("vdm_engine.py", b"VDM Prijslijst Studio"),
        ("app.py", b"VDM Prijslijst Studio"),
        ("pakbon_engine.py", b"VDM Prijslijst Studio"),
        ("weekplan_engine.py", b"VDM Prijslijst Studio"),
        ("static/weekplan.css", b"VDM Weekplanning"),
        ("static/weekplan.js", b"VDM Weekplanning"),
    )
    for rel_path, marker in sync_targets:
        url = f"{raw_base}/{rel_path}?t={cache_bust}"
        try:
            req = urllib.request.Request(
                url,
                headers={
                    "User-Agent": "VDM-Studio-Updater",
                    "Cache-Control": "no-cache",
                    "Pragma": "no-cache",
                },
            )
            with urllib.request.urlopen(req, timeout=8.0, context=ssl_ctx) as resp:
                if resp.status == 200:
                    new_bytes = resp.read()
                    if marker in new_bytes:
                        local_path = os.path.join(BASE_DIR, *rel_path.split("/"))
                        os.makedirs(os.path.dirname(local_path), exist_ok=True)
                        old_bytes = b""
                        if os.path.isfile(local_path):
                            with open(local_path, "rb") as f:
                                old_bytes = f.read()
                        if new_bytes != old_bytes:
                            with open(local_path, "wb") as f:
                                f.write(new_bytes)
                            updated_files.append(rel_path)
        except urllib.error.HTTPError as e:
            if e.code == 404:
                continue  # Nieuw bestand staat eventueel nog niet op remote
            return {"ok": False, "updated": updated_files, "message": f"Update-server gaf HTTP {e.code}."}
        except Exception as e:
            return {"ok": False, "updated": [], "message": f"Update-server nog niet bereikbaar of offline ({e})."}

    if updated_files:
        return {"ok": True, "updated": updated_files, "message": f"Geüpdatet: {', '.join(updated_files)}."}
    return {"ok": True, "updated": [], "message": f"Je werkt al met de nieuwste versie (v{APP_VERSION})!"}
