#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Pure-Python unittest suite for VDM Studio weekplan_engine."""

import os
import shutil
import sys
import tempfile
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

import weekplan_engine
import pakbon_engine


class TestWeekplanEngine(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp(prefix="vdm_wp_test_")
        self._orig_drop = weekplan_engine.WEEKPLAN_DROP_DIR
        self._orig_out = weekplan_engine.WEEKPLAN_OUT_DIR
        self._orig_data = weekplan_engine.DATA_DIR
        self._orig_ab = weekplan_engine.ADDRESS_BOOK_PATH
        self._orig_st = weekplan_engine.WEEKPLAN_STATE_PATH
        self._orig_key = weekplan_engine.API_SECRET_PATH
        self._orig_pk = pakbon_engine.PAKBON_STATE_PATH

        weekplan_engine.WEEKPLAN_DROP_DIR = os.path.join(self.tmpdir, "weekplanning")
        weekplan_engine.WEEKPLAN_OUT_DIR = os.path.join(self.tmpdir, "output")
        weekplan_engine.DATA_DIR = os.path.join(self.tmpdir, "data")
        weekplan_engine.ADDRESS_BOOK_PATH = os.path.join(self.tmpdir, "data", "leveringsadressen.json")
        weekplan_engine.WEEKPLAN_STATE_PATH = os.path.join(self.tmpdir, "data", "weekplan_state.json")
        weekplan_engine.API_SECRET_PATH = os.path.join(self.tmpdir, "data", "route_optimizer_key.json")
        pakbon_engine.PAKBON_STATE_PATH = os.path.join(self.tmpdir, "data", "pakbon_state.json")
        weekplan_engine.ensure_weekplan_dirs()

    def tearDown(self):
        weekplan_engine.WEEKPLAN_DROP_DIR = self._orig_drop
        weekplan_engine.WEEKPLAN_OUT_DIR = self._orig_out
        weekplan_engine.DATA_DIR = self._orig_data
        weekplan_engine.ADDRESS_BOOK_PATH = self._orig_ab
        weekplan_engine.WEEKPLAN_STATE_PATH = self._orig_st
        weekplan_engine.API_SECRET_PATH = self._orig_key
        pakbon_engine.PAKBON_STATE_PATH = self._orig_pk
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def test_scan_real_lenaers_backorder_and_import_addresses(self):
        real_src = os.path.join(ROOT, "confidential", "pickinglists", "backorderlist Lenaers 41226.xlsx")
        self.assertTrue(os.path.isfile(real_src), "Test-bronbestand backorderlist Lenaers ontbreekt")
        shutil.copy2(real_src, os.path.join(weekplan_engine.WEEKPLAN_DROP_DIR, "backorderlist Lenaers 41226.xlsx"))

        # Import Dynamics CSV address list with fixed Wednesday closure for LENAERS
        csv_bytes = (
            "Klantnr;Klantnaam;Leveringsnaam;Straat;Postcode;Gemeente;Land;Sluitingsdagen;Losnotitie\n"
            "K00000101;Lenaers Afsluitingen BV;LENAERS;Industrieweg 45;3600;Genk;BE;Wo;Heftruck aanwezig\n"
            "K00000102;Bracke Afsluitingen CV;BRACKE;Steenweg 12;9000;Gent;BE;Vr;Achterpoort bellen\n"
        ).encode("utf-8")
        imp = weekplan_engine.import_dynamics_addresses_bytes("klanten_dynamics.csv", csv_bytes)
        self.assertEqual(imp["imported"], 2)

        st = weekplan_engine.scan_weekplan_folder()
        self.assertEqual(len(st["items"]), 1)
        item = st["items"][0]
        self.assertEqual(item["leveringsnaam"], "LENAERS")
        self.assertTrue(item["has_address"])
        self.assertEqual(item["street"], "Industrieweg 45")
        self.assertNotIn("K00000101", item["full_address"])
        self.assertIn("Industrieweg 45", item["full_address"])
        self.assertEqual(item["blocked_days"], [3])
        self.assertEqual(item["fixed_blocked_days"], [3])
        self.assertGreater(item["summary"]["order_count"], 0)
        self.assertGreater(item["summary"]["row_count"], 10)

        # Send to Pakbon tab
        pk_res = weekplan_engine.send_customer_to_pakbon(st, item["id"])
        self.assertTrue(pk_res["ok"])
        pk_loaded = pakbon_engine.load_pakbon_state()
        self.assertEqual(len(pk_loaded["rows"]), len(item["rows"]))

    def test_generate_weekplan_pdf_multipage(self):
        st = weekplan_engine.load_weekplan_state()
        st["last_plan"] = {
            "generated_at": "04/12/2026 14:25",
            "depot": st["settings"]["depot"],
            "params": st["settings"]["params"],
            "summary": {
                "days_used": 2,
                "total_trips": 3,
                "reload_trips": 1,
                "planned_stops": 4,
                "total_load_units": 14,
                "avg_trip_fill_pct": 77.8,
                "total_km": 312.5,
                "total_drive_label": "4u 50m",
                "total_spread_label": "8u 10m",
                "eu_compliant": True,
                "eu_error_count": 0,
            },
            "days": [
                {
                    "day": 1,
                    "day_name": "Maandag",
                    "day_short": "Ma",
                    "is_empty": False,
                    "trips": [
                        {
                            "trip_nr": 1,
                            "is_reload": False,
                            "depart_hhmm": "06:00",
                            "return_hhmm": "09:15",
                            "return_leg_km": 22.0,
                            "return_leg_min": 24.0,
                            "total_km": 58.4,
                            "drive_min": 62.0,
                            "unload_min": 75.0,
                            "break_min": 0.0,
                            "load_units": 6,
                            "stops": [
                                {"seq": 1, "name": "Lenaers BV", "address": "Industrieweg 45, 3600 Genk", "load_units": 4, "arrival_hhmm": "06:35", "departure_hhmm": "07:30", "unload_min": 55, "leg_km": 36.4, "leg_min": 35, "order_refs": ["VO26004832"], "note": "Heftruck"},
                                {"seq": 2, "name": "Hasselt Poorten", "address": "Kempische Steenweg 100, 3500 Hasselt", "load_units": 2, "arrival_hhmm": "07:50", "departure_hhmm": "08:25", "unload_min": 35, "leg_km": 16.0, "leg_min": 20, "order_refs": ["VO26005011"], "note": ""},
                            ],
                            "breaks": [],
                            "maps_urls": ["https://www.google.com/maps/dir/Hulsterweg+19+Tessenderlo/Genk/Hasselt"],
                        },
                        {
                            "trip_nr": 2,
                            "is_reload": True,
                            "reload_start_hhmm": "09:15",
                            "reload_minutes": 45,
                            "depart_hhmm": "10:00",
                            "return_hhmm": "12:10",
                            "return_leg_km": 18.0,
                            "return_leg_min": 20.0,
                            "total_km": 36.0,
                            "drive_min": 40.0,
                            "unload_min": 75.0,
                            "break_min": 0.0,
                            "load_units": 6,
                            "stops": [
                                {"seq": 1, "name": "Geel Afsluitingen", "address": "Antwerpseweg 50, 2440 Geel", "load_units": 6, "arrival_hhmm": "10:20", "departure_hhmm": "11:35", "unload_min": 75, "leg_km": 18.0, "leg_min": 20, "order_refs": ["VO26005110"], "note": "Volle vracht"},
                            ],
                            "breaks": [],
                            "maps_urls": ["https://www.google.com/maps/dir/Hulsterweg+19+Tessenderlo/Geel"],
                        },
                    ],
                },
                {"day": 2, "day_name": "Dinsdag", "day_short": "Di", "is_empty": True, "trips": []},
            ],
            "unassigned": [],
        }
        pdf_res = weekplan_engine.generate_weekplan_pdf(st)
        self.assertTrue(pdf_res["ok"])
        self.assertEqual(pdf_res["pages"], 3)  # 1 overview + 2 trip sheets
        self.assertTrue(os.path.isfile(pdf_res["path"]))
        with open(pdf_res["path"], "rb") as f:
            head = f.read(16)
        self.assertTrue(head.startswith(b"%PDF-1.4"))

    def test_belgian_public_holidays_2026_and_2027(self):
        h2026 = weekplan_engine.belgian_public_holidays(2026)
        self.assertEqual(len(h2026), 10)
        self.assertEqual(h2026["2026-01-01"], "Nieuwjaar")
        self.assertEqual(h2026["2026-04-06"], "Paasmaandag")
        self.assertEqual(h2026["2026-05-14"], "O.H. Hemelvaart")
        self.assertEqual(h2026["2026-05-25"], "Pinkstermaandag")
        self.assertEqual(h2026["2026-12-25"], "Kerstmis")

        h2027 = weekplan_engine.belgian_public_holidays(2027)
        self.assertEqual(h2027["2027-03-29"], "Paasmaandag")
        self.assertEqual(h2027["2027-05-06"], "O.H. Hemelvaart")

    def test_resolve_week_schedule_priority_and_week_isolation(self):
        st = weekplan_engine.load_weekplan_state()
        st["settings"]["drivers"] = weekplan_engine._normalize_drivers([
            {
                "id": "DRV_JAN",
                "name": "Jan",
                "phone": "0470 11 22 33",
                "is_default": True,
                "weekly_rules": {
                    "2": {"status": "active", "earliest_depart_min": 540, "note": "Vaste dinsdag vanaf 09:00"},
                },
            },
            {
                "id": "DRV_PIET",
                "name": "Piet",
                "phone": "0470 99 88 77",
                "is_default": False,
            },
        ])
        st["settings"]["company_closures"] = weekplan_engine._normalize_closures([
            {"start_date": "2026-05-15", "end_date": "2026-05-15", "label": "Brugdag Hemelvaart"},
        ])
        # Selecteer week van Hemelvaart 2026 (ma 11 mei - vr 15 mei)
        weekplan_engine.update_week_schedule(st, {
            "week_monday": "2026-05-11",
            "default_driver_id": "DRV_JAN",
        })
        # Voeg eenmalige override toe op woensdag: invaller Piet + maandag: verlof
        weekplan_engine.update_week_schedule(st, {
            "day": 1,
            "override": {"status": "vacation", "status_label": "Verlof Jan"},
        })
        weekplan_engine.update_week_schedule(st, {
            "day": 3,
            "override": {"status": "active", "driver_id": "DRV_PIET", "allow_reload": False},
        })

        rw = weekplan_engine.resolve_week_schedule(st)
        by_day = {d["day"]: d for d in rw["days"]}
        self.assertEqual(by_day[1]["status"], "vacation")
        self.assertEqual(by_day[2]["earliest_depart_min"], 540)  # uit vaste driver rule
        self.assertEqual(by_day[2]["driver_name"], "Jan")
        self.assertEqual(by_day[3]["driver_name"], "Piet")       # uit override
        self.assertFalse(by_day[3]["allow_reload"])
        self.assertEqual(by_day[4]["status"], "holiday")         # automatisch O.H. Hemelvaart (14/5/2026)
        self.assertEqual(by_day[4]["status_label"], "O.H. Hemelvaart")
        self.assertEqual(by_day[5]["status"], "holiday")         # uit brugdag closure (15/5/2026)
        self.assertEqual(by_day[5]["status_label"], "Brugdag Hemelvaart")
        self.assertEqual(rw["active_day_count"], 2)              # enkel Di & Wo actief

        # Volgende week (18 mei) mag GEEN maandag-verlof of woensdag-invaller uit vorige week meenemen
        weekplan_engine.update_week_schedule(st, {"week_monday": "2026-05-18"})
        rw_next = weekplan_engine.resolve_week_schedule(st)
        by_next = {d["day"]: d for d in rw_next["days"]}
        self.assertEqual(by_next[1]["status"], "active")
        self.assertEqual(by_next[2]["earliest_depart_min"], 540)  # vaste driver rule geldt wel elke week!
        self.assertEqual(by_next[3]["driver_name"], "Jan")
        self.assertEqual(rw_next["active_day_count"], 5)

    def test_central_delivery_hours_address_book_and_csv_import(self):
        csv_bytes = (
            "Klantnr;Klantnaam;Leveringsnaam;Straat;Postcode;Gemeente;Land;Leveringsuren;Losnotitie\n"
            "K00002001;Raster NV;RASTER;Industrielaan 8;3500;Hasselt;BE;06:00-16:00;Vroege levering mogelijk\n"
            "K00002002;Standaard Klant BV;STANDAARD;Kerkstraat 5;3980;Tessenderlo;BE;;Gewoon\n"
        ).encode("utf-8")
        imp = weekplan_engine.import_dynamics_addresses_bytes("klanten.csv", csv_bytes)
        self.assertEqual(imp["imported"], 2)

        book = {e["leveringsnaam"]: e for e in weekplan_engine.load_address_book()}
        self.assertEqual(book["RASTER"]["delivery_open_min"], 360)
        self.assertEqual(book["RASTER"]["delivery_close_min"], 960)
        self.assertIsNone(book["STANDAARD"]["delivery_open_min"])
        self.assertIsNone(book["STANDAARD"]["delivery_close_min"])

        # Verifieer spiegeling naar weekplan items & payload (single source of truth)
        st = weekplan_engine.load_weekplan_state()
        st["items"] = [
            {"id": "WP_RASTER", "leveringsnaam": "RASTER", "load_units": 3, "priority": "must", "summary": {}},
            {"id": "WP_STD", "leveringsnaam": "STANDAARD", "load_units": 2, "priority": "must", "summary": {}},
        ]
        weekplan_engine.refresh_items_with_address_book(st)
        payload = weekplan_engine.build_optimizer_payload(st)
        stops_by_id = {s["id"]: s for s in payload["stops"]}
        self.assertEqual(stops_by_id["WP_RASTER"]["delivery_open_min"], 360)
        self.assertEqual(stops_by_id["WP_RASTER"]["delivery_close_min"], 960)
        self.assertIsNone(stops_by_id["WP_STD"]["delivery_open_min"])
        self.assertEqual(payload["params"]["default_delivery_open_min"], 480)
        self.assertEqual(payload["params"]["default_delivery_close_min"], 990)
        self.assertIn("day_schedules", payload["params"])

    def test_generate_weekplan_pdf_with_driver_holiday_and_wait(self):
        st = weekplan_engine.load_weekplan_state()
        st["last_plan"] = {
            "generated_at": "06/12/2026 12:15",
            "week_label": "Week 20 · ma 11 – vr 15 mei 2026",
            "depot": st["settings"]["depot"],
            "params": st["settings"]["params"],
            "summary": {
                "days_used": 1, "total_trips": 1, "reload_trips": 0, "planned_stops": 2,
                "total_load_units": 5, "avg_trip_fill_pct": 83.3, "total_km": 95.0,
                "total_drive_label": "1u 30m", "total_spread_label": "3u 00m",
                "eu_compliant": True, "eu_error_count": 0,
            },
            "days": [
                {
                    "day": 1, "day_name": "Maandag", "day_short": "Ma", "date_short": "11/5",
                    "status": "active", "driver_name": "Jan Peeters", "driver_phone": "0470 11 22 33",
                    "note": "Start vroeg bij Raster", "is_empty": False,
                    "trips": [{
                        "trip_nr": 1, "is_reload": False, "depart_hhmm": "05:30", "return_hhmm": "09:15",
                        "return_leg_km": 25.0, "return_leg_min": 25.0, "total_km": 95.0,
                        "drive_min": 90.0, "unload_min": 60.0, "wait_min": 15.0, "break_min": 0.0, "load_units": 5,
                        "stops": [
                            {"seq": 1, "name": "Raster NV", "address": "Industrielaan 8, 3500 Hasselt", "load_units": 3,
                             "raw_arrival_hhmm": "06:00", "wait_min": 0, "arrival_hhmm": "06:00", "departure_hhmm": "06:30",
                             "unload_min": 30, "leg_km": 35.0, "leg_min": 30, "delivery_window_label": "06:00–16:00",
                             "order_refs": ["VO26001"], "note": "Vroeg"},
                            {"seq": 2, "name": "Gewone Klant", "address": "Kerkstraat 5, 3980 Tessenderlo", "load_units": 2,
                             "raw_arrival_hhmm": "07:45", "wait_min": 15, "arrival_hhmm": "08:00", "departure_hhmm": "08:30",
                             "unload_min": 30, "leg_km": 35.0, "leg_min": 35, "delivery_window_label": "08:00–16:30",
                             "order_refs": ["VO26002"], "note": ""},
                        ],
                        "breaks": [], "maps_urls": [],
                    }],
                },
                {"day": 4, "day_name": "Donderdag", "day_short": "Do", "date_short": "14/5",
                 "status": "holiday", "status_label": "O.H. Hemelvaart", "is_empty": True, "trips": []},
            ],
            "unassigned": [],
        }
        pdf_res = weekplan_engine.generate_weekplan_pdf(st)
        self.assertTrue(pdf_res["ok"])
        self.assertEqual(pdf_res["pages"], 2)
        self.assertTrue(os.path.isfile(pdf_res["path"]))


if __name__ == "__main__":
    unittest.main()
