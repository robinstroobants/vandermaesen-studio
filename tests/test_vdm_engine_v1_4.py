#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Integratie- en regressietests voor VDM Studio v1.4.0 (5-tab klantenconfig, multi-mail .eml & 33-tab bronfile 20270104)."""

import email
from email import policy
import os
import shutil
import sys
import tempfile
import unittest
import zipfile
import xml.etree.ElementTree as ET

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import vdm_engine

NICK_MAIL_DIR = os.path.join(ROOT, "confidential", "mail_20261211_nick")
NEW_KLANTEN_XLSX = os.path.join(NICK_MAIL_DIR, "Overzicht speciale voorwaarden klanten 081226.xlsx")
NEW_BRON_XLSX = os.path.join(NICK_MAIL_DIR, "Art. Prijzen_BRON_20270104.xlsx")


@unittest.skipUnless(
    os.path.exists(NEW_KLANTEN_XLSX) and os.path.exists(NEW_BRON_XLSX),
    "Vertrouwelijke testbestanden uit Nicks mail niet aanwezig op dit systeem.",
)
class TestVdmEngineV14(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="vdm_v14_test_")

    def tearDown(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_5tab_klantenconfig_parsing_and_roundtrip(self):
        customers = vdm_engine.parse_master_klantenconfig_complete(NEW_KLANTEN_XLSX)
        self.assertEqual(len(customers), 95)

        active = [c for c in customers if c["actief"]]
        self.assertEqual(len(active), 60)
        self.assertEqual(sum(1 for c in active if c["groep"] == "STANDAARD_ROOD"), 38)
        self.assertEqual(sum(1 for c in active if c["groep"] == "CATEGORIE_BLAUW"), 10)
        self.assertEqual(sum(1 for c in active if c["groep"] == "SPECIALS"), 12)
        self.assertEqual(sum(1 for c in customers if c["groep"] == "INACTIEF"), 26)
        self.assertEqual(sum(1 for c in customers if c["groep"] == "STOPGEZET"), 8)
        self.assertEqual(sum(1 for c in customers if c["groep"] == "SPORADISCH"), 1)

        # Alle 60 actieve klanten hebben een F&O klantnummer
        for c in active:
            self.assertTrue(c["klantnr"].startswith("K"), f"Ontbrekend klantnr bij {c['klantnaam']}")

        by_name = {c["klantnaam"]: c for c in customers}

        # Check specifieke klantregels & voornaam-extractie
        anma = by_name["ANMABETON BV"]
        self.assertEqual(anma["aanspreking"], "Goedemiddag Mario,\nGoedemiddag Anja,")
        self.assertAlmostEqual(anma["korting_rp"], 0.08)
        self.assertAlmostEqual(anma["korting_vpi"], 0.08)

        dfence = by_name["D-FENCE"]
        self.assertEqual(dfence["aanspreking"], "Goedemiddag Glenn,")

        euro = by_name["EURO-FENCING"]
        self.assertEqual(euro["taal"], "FR")
        self.assertEqual(euro["aanspreking"], "Bonjour Dani,")

        bologne = by_name["BOLOGNE SRL"]
        self.assertEqual(bologne["taal"], "FR")
        self.assertEqual(bologne["tabbladen"], ["SKP", "VDM BAND"])
        self.assertEqual(bologne["aanspreking"], "Bonjour Jérémy,")

        moulan = by_name["MOULAN"]
        self.assertFalse(moulan["actief"])
        self.assertEqual(moulan["taal"], "NL")

        lenaers = by_name["LENAERS"]
        self.assertEqual(lenaers["meha_mode"], "LENAERS")
        self.assertTrue(lenaers["geen_meerkost_7016"])
        self.assertTrue(lenaers["special_vpu"])

        lmdp = by_name["LM - DE PRIL BV"]
        self.assertEqual(lmdp["meha_mode"], "LMDP")
        self.assertTrue(lmdp["geen_meerkost_7016"])

        coden = by_name["CODEN TRADE SPRL"]
        self.assertIn("VDM-poorten", coden["todo_verkoop"])
        self.assertEqual(coden["aanspreking"], "Bonjour Marie-Noëlle,\nBonjour Virginie,")

        # Lossless 5-tab round-trip test
        rt_xlsx = os.path.join(self.tmpdir, "00_MASTER_ROUNDTRIP.xlsx")
        vdm_engine.generate_master_klantenconfig_excel(customers, rt_xlsx)
        wb_rt = openpyxl.load_workbook(rt_xlsx, data_only=True)
        self.assertEqual(wb_rt.sheetnames, ["CATEGORIE ROOD", "CATEGORIE BLAUW", "SPECIALS", "INACTIEF", "SPORADISCH"])

        reloaded = vdm_engine.parse_master_klantenconfig_complete(rt_xlsx)
        self.assertEqual(len(reloaded), len(customers))
        for orig, rel in zip(customers, reloaded):
            self.assertEqual(orig["klantnaam"], rel["klantnaam"])
            self.assertEqual(orig["klantnr"], rel["klantnr"])
            self.assertEqual(orig["actief"], rel["actief"])
            self.assertEqual(orig["groep"], rel["groep"])
            self.assertEqual(orig["taal"], rel["taal"])
            self.assertEqual(orig["tabbladen"], rel["tabbladen"])
            self.assertAlmostEqual(orig["korting_rp"], rel["korting_rp"], places=5)
            self.assertAlmostEqual(orig["korting_vpi"], rel["korting_vpi"], places=5)
            self.assertAlmostEqual(orig["korting_ep_lt10"], rel["korting_ep_lt10"], places=5)
            self.assertAlmostEqual(orig["korting_ep_ge10"], rel["korting_ep_ge10"], places=5)
            self.assertEqual(orig["todo_verkoop"], rel["todo_verkoop"])

    def test_new_bronfile_20270104_calculations_security_and_multi_eml(self):
        customers = vdm_engine.parse_master_klantenconfig_complete(NEW_KLANTEN_XLSX)
        by_name = {c["klantnaam"]: c for c in customers}
        settings = dict(vdm_engine.DEFAULT_SETTINGS)
        settings["ingangsdatum_iso"] = "2027-02-01"

        # Preflight detecteert de 4 #VALUE! cellen op MAGNELUS
        pf = vdm_engine.inspect_bron_preflight(NEW_BRON_XLSX)
        self.assertEqual(pf["sheet_count"], 33)
        self.assertEqual(len(pf["error_cells"]), 4)
        self.assertGreater(pf["nog_aanmaken_count"], 100)

        # Test een klant met ALLE speciale opties + RP VP 1 + RP PRES + VPB + MAGNELUS:
        # We nemen LENAERS (16% RP/VPI/VPZ, MEHA LENAERS, Spec VPU, RAL 7016=9005) en voegen RP PRES + RP VP 1 toe om alle 32 tabs tegelijk te verifiëren
        test_cust = dict(by_name["LENAERS"])
        test_cust["tabbladen"] = [code for code, _ in vdm_engine.MASTER_5TAB_TAB_COLUMNS]

        xlsx_out = vdm_engine.generate_customer_workbook(
            test_cust, bron_path=NEW_BRON_XLSX, out_dir=self.tmpdir, settings=settings
        )
        sec = vdm_engine.audit_workbook_security(xlsx_out)
        self.assertTrue(sec["veilig"], f"Security audit faalde: {sec}")

        wb = openpyxl.load_workbook(xlsx_out, data_only=True)
        self.assertEqual(len(wb.sheetnames), 33)

        # 1. RP (16% korting: 9.60 * 0.84 = 8.064)
        self.assertAlmostEqual(wb["RP"]["I9"].value, 9.60 * 0.84, places=4)

        # 2. RP V 2 (16% korting enkel op paal 9.60 -> 8.064 + 0.451 verpakking = 8.515; interne kolommen M..X gestript!)
        self.assertAlmostEqual(wb["RP V 2"]["J9"].value, 9.60 * 0.84 + 0.451, places=4)
        self.assertIsNone(wb["RP V 2"]["M1"].value)
        self.assertIsNone(wb["RP V 2"]["X2"].value)

        # 3. RP V 30 (RP!H33 = 9.486 * 0.84 + 0.342 = 8.31024)
        self.assertAlmostEqual(wb["RP V 30"]["J9"].value, 9.486 * 0.84 + 0.342, places=4)

        # 4. RP VP 1 (RP!H15 = 5.664 * 0.84 + 0.814 = 5.57176)
        self.assertAlmostEqual(wb["RP VP 1"]["J9"].value, 5.664 * 0.84 + 0.814, places=4)

        # 5. RP PRES: r9 = RP!I15 + 0.33 én nieuwe dia-60 r17 = RP!I35 + 0.38!
        rp_i15 = wb["RP"]["I15"].value
        rp_i35 = wb["RP"]["I35"].value
        self.assertAlmostEqual(wb["RP PRES"]["F9"].value, rp_i15 + 0.33, places=4)
        self.assertAlmostEqual(wb["RP PRES"]["F17"].value, rp_i35 + 0.38, places=4)

        # 6. VPI & VPZ: beide krijgen 16% korting én RAL 7016 = RAL 6005 voor LENAERS!
        self.assertAlmostEqual(wb["VPI"]["F9"].value, 9.907595 * 0.84, places=4)
        self.assertAlmostEqual(wb["VPI"]["F10"].value, 9.907595 * 0.84, places=4)
        self.assertAlmostEqual(wb["VPZ"]["F8"].value, 7.195 * 0.84, places=4)
        self.assertAlmostEqual(wb["VPZ"]["F9"].value, 7.195 * 0.84, places=4)

        # 7. BPH: nieuwe gelakte stalen houders op rij 15..20 houden kolom J (palletprijs) leeg
        self.assertIsNotNone(wb["BPH"]["J11"].value)
        self.assertIsNone(wb["BPH"]["J15"].value)

        # 8. MEHA GP: voettekst op rij 45 bewaard + speciale LENAERS prijs in kolom H
        self.assertAlmostEqual(wb["MEHA GP"]["H10"].value, 27.599, places=3)
        self.assertIn("orders@vandermaesen-nv.com", str(wb["MEHA GP"]["C45"].value or ""))

        # 9. MAGNELUS: poortkorting 53,2% (<10 st) op poorten én set-vermenigvuldiging op toebehoren, #VALUE! -> 'Op aanvraag'
        d1 = test_cust["korting_ep_lt10"]  # 0.532
        self.assertAlmostEqual(wb["MAGNELUS"]["G11"].value, 5355.921969 * (1.0 - d1), places=2)
        self.assertAlmostEqual(wb["MAGNELUS"]["G19"].value, (68.376068 * (1.0 - d1)) * 2.0, places=2)
        self.assertAlmostEqual(wb["MAGNELUS"]["G21"].value, (189.615385 * (1.0 - d1)) * 4.0, places=2)
        self.assertEqual(wb["MAGNELUS"]["E25"].value, "Op aanvraag")
        self.assertEqual(wb["MAGNELUS"]["G25"].value, "Op aanvraag")

        # 10. Multi-recipient .eml test op een klant met 4 ';'-gescheiden e-mailadressen
        lmdp = by_name["LM - DE PRIL BV"]
        expected_addrs = vdm_engine.parse_email_list(lmdp["email"])
        self.assertEqual(len(expected_addrs), 4)
        eml_path = vdm_engine.generate_customer_eml(lmdp, xlsx_out, out_dir=self.tmpdir, settings=settings)
        with open(eml_path, "rb") as f:
            parsed_msg = email.message_from_binary_file(f, policy=policy.default)
        self.assertEqual(len(parsed_msg.defects), 0)
        to_hdr = parsed_msg["To"]
        self.assertNotIn(";", to_hdr)
        for addr in expected_addrs:
            self.assertIn(addr, to_hdr)

        # 11. Dynamics 365 F&O export met 4 tabbladen en 0 'ONTBREEKT' bij actieve klanten
        active = [c for c in customers if c["actief"]]
        fo_path = vdm_engine.generate_dynamics_fo_export(
            customers=active, bron_path=NEW_BRON_XLSX, out_dir=self.tmpdir, settings=settings
        )
        wb_fo = openpyxl.load_workbook(fo_path, data_only=True)
        self.assertEqual(
            wb_fo.sheetnames,
            ["1_D365FO_Importlijst", "2_Brutoprijzen_Staffels", "3_D365FO_Klantkortingen", "4_Nog_Aan_Te_Maken_FO"],
        )
        ws_disc = wb_fo["3_D365FO_Klantkortingen"]
        for r in range(2, ws_disc.max_row + 1):
            self.assertNotEqual(ws_disc.cell(r, 2).value, "ONTBREEKT")


if __name__ == "__main__":
    unittest.main()
