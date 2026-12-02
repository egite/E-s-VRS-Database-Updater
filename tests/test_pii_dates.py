"""The date in a PII tag records when the owner was first redacted.

Run with:  python -m unittest discover tests
"""

import os
import sqlite3
import tempfile
import unittest

from vrs_updater.vrs_merge import _merge_faa, _merge_opensky


class _NoSils:
    def determine_silhouette(self, model, manufacturer):
        return "", False


def _make_faa(path, owner):
    conn = sqlite3.connect(path)
    conn.execute("CREATE TABLE Aircraft_Reference (Type, Manufacturer, Model)")
    conn.execute("INSERT INTO Aircraft_Reference VALUES ('T1', 'Cessna', '750')")
    conn.execute("CREATE TABLE Master (ICAO, Registration, Owner_Name, Year, Type,"
                 " Manufacturer_Kit, Type_Kit)")
    conn.execute("INSERT INTO Master VALUES ('A038C7', 'N113QS', ?, '2000', 'T1',"
                 " '', '')", (owner,))
    conn.commit()
    conn.close()


def _make_opensky(path, operator):
    conn = sqlite3.connect(path)
    conn.execute("CREATE TABLE Aircraft (ICAO, Registration, Manufacturer, Model,"
                 " ModelIcao, Operator, OperatorIcao, Serial, YearBuilt)")
    conn.execute("INSERT INTO Aircraft VALUES ('A038C7', 'N113QS', 'Cessna', '750',"
                 " 'C750', ?, '', '', '')", (operator,))
    conn.commit()
    conn.close()


def _run(tmp, existing_operator, faa_owner, opensky_operator, order):
    faa = os.path.join(tmp, "faa.sqb")
    opensky = os.path.join(tmp, "opensky.sqb")
    _make_faa(faa, faa_owner)
    _make_opensky(opensky, opensky_operator)
    existing = {"A038C7": {"Icao": "A038C7", "Registration": "N113QS",
                           "Operator": existing_operator}}
    merges = {
        "OpenSky": lambda: _merge_opensky(opensky, existing, set(), _NoSils(),
                                          False, "now"),
        "FAA": lambda: _merge_faa(faa, existing, set(), _NoSils(), False, "now"),
    }
    for name in order:
        merges[name]()
    return existing["A038C7"]["Operator"]


ORDERS = [("OpenSky", "FAA"), ("FAA", "OpenSky")]
TAGGED = "--Old PII (16-Mar-2026): Netjets Sales Inc"


class PiiTagDates(unittest.TestCase):

    def run_merges(self, existing_operator, faa_owner, opensky_operator, order):
        with tempfile.TemporaryDirectory() as tmp:
            return _run(tmp, existing_operator, faa_owner, opensky_operator, order)

    def test_tag_date_survives_opensky_operator(self):
        for order in ORDERS:
            for tag in ("--Old PII", "--Old FAA", "--PII Kit"):
                with self.subTest(order=order, tag=tag):
                    tagged = f"{tag} (16-Mar-2026): Netjets Sales Inc"
                    self.assertEqual(
                        self.run_merges(tagged, "", "NetJets", order), tagged)

    def test_newly_redacted_owner_is_tagged(self):
        result = self.run_merges("Netjets Sales Inc", "", "", ORDERS[0])
        self.assertTrue(result.startswith("--Old PII ("), result)
        self.assertTrue(result.endswith("): Netjets Sales Inc"), result)

    def test_published_owner_replaces_tag(self):
        self.assertEqual(
            self.run_merges(TAGGED, "New Owner LLC", "NetJets", ORDERS[0]),
            "New Owner LLC")


if __name__ == "__main__":
    unittest.main()
