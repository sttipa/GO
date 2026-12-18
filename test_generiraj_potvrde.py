import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

import generiraj_potvrde as app


class SharedGoDatesTests(unittest.TestCase):
    def test_parse_shared_go_dates(self):
        org = {
            "zajednicki_go_datumi": [
                "02.01.2026.",
                "24.12.2026.",
                "neispravno",
            ]
        }
        dates = app.parse_shared_go_dates(org)
        self.assertEqual(len(dates), 2)
        self.assertIn(app.datetime.strptime("02.01.2026.", "%d.%m.%Y.").date(), dates)
        self.assertIn(app.datetime.strptime("24.12.2026.", "%d.%m.%Y.").date(), dates)

    def test_extract_go_days_excludes_shared_dates(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet["A1"] = "ZA PROSINAC 2026"
        sheet["B2"] = "Ivana Ivić (radnica)"
        sheet["A3"] = "Datum"
        sheet["B3"] = "GO"
        sheet["A4"] = 2
        sheet["B4"] = 8
        sheet["A5"] = 24
        sheet["B5"] = 8
        sheet["A6"] = 31
        sheet["B6"] = 8

        with tempfile.TemporaryDirectory() as temp_dir:
            xlsx = Path(temp_dir) / "evidencija.xlsx"
            workbook.save(xlsx)
            shared = app.parse_shared_go_dates({
                "zajednicki_go_datumi": ["24.12.2026.", "31.12.2026."]
            })
            records = app.extract_go_days(xlsx, shared)

        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["days"], [2])
        self.assertEqual(records[0]["zajednicki_go_dani"], [24, 31])


class ConfirmationUrbrojTests(unittest.TestCase):
    def test_radno_mjesto_uses_independent_placeholder(self):
        employee = {
            "ime": "Ivana Ivić",
            "oib": "12345678901",
            "spol": "F",
            "radno_mjesto": "Spremačica",
            "rjesenje": {
                "klasa": "OG/26-01/133",
                "urbroj": "10-00-08/02-26-114",
                "datum": "25.02.2026.",
            },
        }
        replacements = app.build_replacements(
            employee,
            {},
            {"jedinica_tekst": "Šumariji Ogulin"},
            [2],
            12,
            2026,
            app.date(2026, 12, 18),
        )
        self.assertEqual(
            replacements["na radnom mjestu ____________________________________"],
            "na radnom mjestu Spremačica",
        )

    def test_urbroj_is_taken_from_unit(self):
        employee = {
            "ime": "Ivana Ivić",
            "oib": "12345678901",
            "spol": "F",
            "radno_mjesto": "Spremačica",
            "rjesenje": {
                "klasa": "OG/26-01/133",
                "urbroj": "10-00-08/02-26-114",
                "datum": "25.02.2026.",
            },
        }
        organization = {"urbroj_potvrde_prefiks": "10-00-01/01-26-"}

        ogulin = {"jedinica_tekst": "Šumariji Ogulin", "urbroj_potvrde_prefiks": "10-04/02-26-"}
        ogulin_replacements = app.build_replacements(
            employee, organization, ogulin, [2], 1, 2026, app.date(2026, 1, 5)
        )
        self.assertEqual(
            ogulin_replacements["UR.BROJ: 10-00-01/01-26-"],
            "UR.BROJ: 10-04/02-26-",
        )

        proizvodni = {"jedinica_tekst": "Proizvodnom odjelu", "urbroj_potvrde_prefiks": "10-00-01/01-26-"}
        proizvodni_replacements = app.build_replacements(
            employee, organization, proizvodni, [2], 1, 2026, app.date(2026, 1, 5)
        )
        self.assertEqual(
            proizvodni_replacements["UR.BROJ: 10-00-01/01-26-"],
            "UR.BROJ: 10-00-01/01-26-",
        )


if __name__ == "__main__":
    unittest.main()
