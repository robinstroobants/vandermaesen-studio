#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Pure-Python unittest suite voor pakbon_engine (rolselectie + opmerking notice in PDF & Excel)."""

import os
import json
import re
import shutil
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
import zlib
from http.server import HTTPServer

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import app
import pakbon_engine
import weekplan_engine


def _sample_state(opmerking=""):
    ral_9005 = pakbon_engine.resolve_ral_style("RAL 9005B")
    ral_6005 = pakbon_engine.resolve_ral_style("RAL 6005")
    rows = [
        {
            "id": "L0001",
            "orig_pos": 0,
            "leveringsnaam": "RASTER AFSLUITINGEN BVBA",
            "kleur": "RAL 9005B",
            "kleur_key": ral_9005["kleur_key"],
            "ral_code": ral_9005["ral_code"],
            "ral_bg": ral_9005["bg_hex"],
            "ral_fg": ral_9005["text_hex"],
            "ral_light": ral_9005["is_light"],
            "tekst": "DOORVOERKOP 60/42",
            "aantal": 500.0,
            "aantal_str": "500",
            "klaar_gezet": "",
            "geladen": "",
            "productie": "",
            "verkooporder": "VO26005326",
            "klantverwijzing": "",
            "bestelopdracht": "Mail Rudi 9/12/26",
            "is_retour": False,
            "niet_gelakt": False,
        },
        {
            "id": "L0002",
            "orig_pos": 1,
            "leveringsnaam": "RASTER AFSLUITINGEN BVBA",
            "kleur": "RAL 6005",
            "kleur_key": ral_6005["kleur_key"],
            "ral_code": ral_6005["ral_code"],
            "ral_bg": ral_6005["bg_hex"],
            "ral_fg": ral_6005["text_hex"],
            "ral_light": ral_6005["is_light"],
            "tekst": "VERBINDINGSSTUK 42",
            "aantal": 200.0,
            "aantal_str": "200",
            "klaar_gezet": "",
            "geladen": "",
            "productie": "",
            "verkooporder": "VO26005326",
            "klantverwijzing": "",
            "bestelopdracht": "Mail Rudi 9/12/26",
            "is_retour": False,
            "niet_gelakt": False,
        },
    ]
    return {
        "source_filename": "Orderregels_Raster.xlsx",
        "loaded_at": "09/12/2026 09:31",
        "klant_label": "RASTER AFSLUITINGEN BVBA",
        "klanten": ["RASTER AFSLUITINGEN BVBA"],
        "headers": ["Leveringsnaam", "Kleur", "Tekst", "Aantal"],
        "opmerking": opmerking,
        "rows": rows,
    }


def _extract_pdf_streams_text(pdf_path):
    with open(pdf_path, "rb") as f:
        raw = f.read()
    page_count_match = re.search(rb"/Type /Pages /Kids \[[^\]]*\] /Count (\d+)", raw)
    page_count = int(page_count_match.group(1)) if page_count_match else 0
    decoded_streams = []
    for m in re.finditer(rb"stream\n(.*?)\nendstream", raw, re.DOTALL):
        comp = m.group(1)
        decoded_streams.append(zlib.decompress(comp).decode("latin1"))
    return page_count, decoded_streams


class TestPakbonEngine(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="vdm_pk_test_")
        self._orig_out = pakbon_engine.PAKBON_OUT_DIR
        self._orig_st = pakbon_engine.PAKBON_STATE_PATH
        pakbon_engine.PAKBON_OUT_DIR = os.path.join(self.tmpdir, "out")
        pakbon_engine.PAKBON_STATE_PATH = os.path.join(self.tmpdir, "pakbon_state.json")

    def tearDown(self):
        pakbon_engine.PAKBON_OUT_DIR = self._orig_out
        pakbon_engine.PAKBON_STATE_PATH = self._orig_st
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_normalize_pakbon_roles(self):
        self.assertEqual(
            pakbon_engine.normalize_pakbon_roles(None),
            ["picker", "chauffeur", "nick"],
        )
        self.assertEqual(
            pakbon_engine.normalize_pakbon_roles(["master"]),
            ["nick"],
        )
        self.assertEqual(
            pakbon_engine.normalize_pakbon_roles(["nick", "picker"]),
            ["picker", "nick"],
        )
        with self.assertRaises(ValueError):
            pakbon_engine.normalize_pakbon_roles([])
        with self.assertRaises(ValueError):
            pakbon_engine.normalize_pakbon_roles(["onbekend"])

    def test_pdf_role_selection_and_notice_box(self):
        # 1. Enkel Master met Nicks voorbeeldopmerking
        st_note = _sample_state(opmerking="10/12 of 11/12 afhalen")
        pdf_master = pakbon_engine.generate_pakbon_pdf(st_note, roles=["nick"])
        self.assertIn("_Master_", os.path.basename(pdf_master))
        pages, streams = _extract_pdf_streams_text(pdf_master)
        self.assertEqual(pages, 1)
        self.assertIn("(OPMERKING)", streams[0])
        self.assertIn("(10/12 of 11/12 afhalen)", streams[0])
        self.assertIn(r"MASTER OVERZICHT \(CONTROLE\)", streams[0])
        self.assertIn("(Pagina 1 van 1)", streams[0])

        # 2. Picker + Master (2 pagina's, beide met notice)
        pdf_two = pakbon_engine.generate_pakbon_pdf(st_note, roles=["nick", "picker"])
        self.assertIn("_Picker_Master_", os.path.basename(pdf_two))
        pages2, streams2 = _extract_pdf_streams_text(pdf_two)
        self.assertEqual(pages2, 2)
        self.assertIn("MAGAZIJN PICKLIJST", streams2[0])
        self.assertIn("(10/12 of 11/12 afhalen)", streams2[0])
        self.assertIn(r"MASTER OVERZICHT \(CONTROLE\)", streams2[1])
        self.assertIn("(10/12 of 11/12 afhalen)", streams2[1])
        self.assertIn("(Pagina 2 van 2)", streams2[1])

        # 3. Alle 3 zonder opmerking -> geen OPMERKING-notice in stream
        st_empty = _sample_state(opmerking="")
        pdf_all = pakbon_engine.generate_pakbon_pdf(st_empty, roles=["picker", "chauffeur", "nick"])
        self.assertIn("_Alle3_", os.path.basename(pdf_all))
        pages3, streams3 = _extract_pdf_streams_text(pdf_all)
        self.assertEqual(pages3, 3)
        for s in streams3:
            self.assertNotIn("(OPMERKING)", s)

    def test_pdf_multiline_notice(self):
        st_multi = _sample_state(
            opmerking="10/12 of 11/12 afhalen\nKlaarzetten aan poort 2 — klant belt 30 min vooraf"
        )
        pdf_p = pakbon_engine.generate_pakbon_pdf(st_multi, roles=["picker"])
        pages, streams = _extract_pdf_streams_text(pdf_p)
        self.assertEqual(pages, 1)
        self.assertIn("(OPMERKING)", streams[0])
        self.assertIn("(10/12 of 11/12 afhalen)", streams[0])
        self.assertIn("Klaarzetten aan poort 2", streams[0])

    def test_xlsx_with_and_without_notice_ooxml_order(self):
        # Met opmerking
        st_note = _sample_state(opmerking="10/12 of 11/12 afhalen")
        xlsx_note = pakbon_engine.generate_pakbon_xlsx(st_note)
        with zipfile.ZipFile(xlsx_note, "r") as z:
            sst_xml = z.read("xl/sharedStrings.xml").decode("utf-8")
            self.assertIn("OPMERKING:   10/12 of 11/12 afhalen", sst_xml)
            wb_xml = z.read("xl/workbook.xml").decode("utf-8")
            self.assertIn("$1:$2", wb_xml)
            for idx in (1, 2, 3):
                ws_raw = z.read(f"xl/worksheets/sheet{idx}.xml").decode("utf-8")
                ET.fromstring(ws_raw)  # valide XML
                self.assertIn("<mergeCells count=\"1\">", ws_raw)
                # Strikte OOXML volgorde: sheetData -> mergeCells -> pageMargins
                self.assertLess(ws_raw.index("</sheetData>"), ws_raw.index("<mergeCells"))
                self.assertLess(ws_raw.index("</mergeCells>"), ws_raw.index("<pageMargins"))
                self.assertIn('ySplit="2"', ws_raw)

        # Zonder opmerking
        st_empty = _sample_state(opmerking="")
        xlsx_empty = pakbon_engine.generate_pakbon_xlsx(st_empty)
        with zipfile.ZipFile(xlsx_empty, "r") as z:
            wb_xml = z.read("xl/workbook.xml").decode("utf-8")
            self.assertIn("$1:$1", wb_xml)
            ws1 = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
            self.assertNotIn("<mergeCells", ws1)
            self.assertIn('ySplit="1"', ws1)

    def test_weekplan_send_to_pakbon_preserves_note(self):
        wp_state = {
            "items": [
                {
                    "id": "WP_RASTER",
                    "leveringsnaam": "RASTER AFSLUITINGEN BVBA",
                    "klantnaam": "RASTER AFSLUITINGEN BVBA",
                    "source_files": ["Raster.xlsx"],
                    "note": "10/12 of 11/12 afhalen",
                    "rows": _sample_state()["rows"],
                }
            ]
        }
        res = weekplan_engine.send_customer_to_pakbon(wp_state, "WP_RASTER")
        self.assertTrue(res["ok"])
        loaded = pakbon_engine.load_pakbon_state()
        self.assertEqual(loaded["opmerking"], "10/12 of 11/12 afhalen")

    def test_http_api_pakbon_opmerking_and_selective_pdf(self):
        pakbon_engine.save_pakbon_state(_sample_state(opmerking=""))
        srv = HTTPServer(("127.0.0.1", 0), app.StudioHandler)
        port = srv.server_address[1]
        t = threading.Thread(target=srv.serve_forever, daemon=True)
        t.start()
        try:
            def post_json(path, data):
                req = urllib.request.Request(
                    f"http://127.0.0.1:{port}{path}",
                    data=json.dumps(data).encode("utf-8"),
                    headers={"Content-Type": "application/json"},
                    method="POST",
                )
                with urllib.request.urlopen(req, timeout=5) as resp:
                    return resp.status, json.loads(resp.read().decode("utf-8"))

            # 1. set_opmerking
            code, res = post_json("/api/pakbon/set_opmerking", {"opmerking": "10/12 of 11/12 afhalen"})
            self.assertEqual(code, 200)
            self.assertTrue(res["ok"])
            self.assertEqual(pakbon_engine.load_pakbon_state()["opmerking"], "10/12 of 11/12 afhalen")

            # 2. export_pdf met enkel Picker + Master én live aangepaste opmerking
            code, pdf_res = post_json(
                "/api/pakbon/export_pdf",
                {"roles": ["picker", "nick"], "opmerking": "Donderdag 10/12 afhalen"},
            )
            self.assertEqual(code, 200)
            self.assertTrue(pdf_res["ok"])
            self.assertIn("_Picker_Master_", pdf_res["filename"])
            self.assertEqual(pakbon_engine.load_pakbon_state()["opmerking"], "Donderdag 10/12 afhalen")

            pdf_file = os.path.join(pakbon_engine.PAKBON_OUT_DIR, pdf_res["filename"])
            pages, streams = _extract_pdf_streams_text(pdf_file)
            self.assertEqual(pages, 2)
            self.assertIn("(Donderdag 10/12 afhalen)", streams[0])
            self.assertIn("(Donderdag 10/12 afhalen)", streams[1])

            # 3. export_pdf zonder rollen -> 400 Bad Request
            req_bad = urllib.request.Request(
                f"http://127.0.0.1:{port}/api/pakbon/export_pdf",
                data=json.dumps({"roles": []}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with self.assertRaises(urllib.error.HTTPError) as ctx:
                urllib.request.urlopen(req_bad, timeout=5)
            self.assertEqual(ctx.exception.code, 400)
            ctx.exception.close()

            # 4. export_xlsx neemt opmerking ook meteen mee
            code, xlsx_res = post_json(
                "/api/pakbon/export_xlsx",
                {"opmerking": "Vrijdag 11/12 afhalen"},
            )
            self.assertEqual(code, 200)
            self.assertTrue(xlsx_res["ok"])
            self.assertEqual(pakbon_engine.load_pakbon_state()["opmerking"], "Vrijdag 11/12 afhalen")
        finally:
            srv.shutdown()
            srv.server_close()

    def test_statiegeld_pallet_table_in_pdf_and_xlsx(self):
        st = _sample_state(opmerking="")
        pdf_path = pakbon_engine.generate_pakbon_pdf(st, roles=["picker", "chauffeur", "nick"])
        pages, streams = _extract_pdf_streams_text(pdf_path)
        self.assertEqual(pages, 3)
        for stream in streams:
            self.assertIn("(STATIEGELD-PALLETTEN", stream)
            self.assertIn("(P101150)", stream)
            self.assertIn("(EUROPALLET)", stream)
            self.assertIn("(P100200)", stream)
            self.assertIn("(VDM-PALLET)", stream)
            self.assertIn("(RAL 9005)", stream)
            self.assertIn("(RAL 6005)", stream)
            self.assertIn("(Mee)", stream)
            self.assertIn("(Retour)", stream)
        # Op chauffeurslijst moet de pallettentabel bóven de handtekeningstrook staan
        self.assertLess(streams[1].index("(VDM-PALLET)"), streams[1].index("(Handtekening klant:"))

        # Pagina-overloop test: 21 rijen vullen pagina 1 bijna vol -> pallettentabel mag op pagina 2 geen loze ordertabel-header tekenen
        many_rows = []
        base_row = st["rows"][0]
        for idx in range(21):
            r_copy = dict(base_row)
            r_copy["id"] = f"L{idx+1:04d}"
            r_copy["tekst"] = f"RP 48-1,5-2000 ORDERREGEL {idx+1}"
            many_rows.append(r_copy)
        st_many = dict(st)
        st_many["rows"] = many_rows
        pdf_many = pakbon_engine.generate_pakbon_pdf(st_many, roles=["picker"])
        p_many, s_many = _extract_pdf_streams_text(pdf_many)
        self.assertGreaterEqual(p_many, 2)
        self.assertIn("(EUROPALLET)", s_many[-1])

        # Controleer Excel-export (alle 3 tabbladen)
        xlsx_path = pakbon_engine.generate_pakbon_xlsx(st)
        with zipfile.ZipFile(xlsx_path, "r") as z:
            sst_xml = z.read("xl/sharedStrings.xml").decode("utf-8")
            for term in ("Artikel", "Omschrijving", "Configuratie", "Mee", "Retour", "P101150", "EUROPALLET", "P100200", "VDM-PALLET", "RAL 9005", "RAL 6005"):
                self.assertIn(term, sst_xml)
            for idx in (1, 2, 3):
                ET.fromstring(z.read(f"xl/worksheets/sheet{idx}.xml"))


if __name__ == "__main__":
    unittest.main()
