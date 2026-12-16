import copy
import json
import unittest
from unittest.mock import patch

from composition_tracker import (
    choose_composition_snapshot, fetch_constituent_file, parse_sector_chart,
    strip_trailing_commas,
)


class OfficialWeightSourceTest(unittest.TestCase):
    item = {"slug": "nifty-100", "name": "NIFTY 100"}
    page_url = "https://www.niftyindices.com/indices/equity/broad-based-indices/nifty-100"
    data_url = "https://liveindexsa.niftyindices.com/jsonfiles/Sector/SectorialIndexDataNIFTY%20100_Sector.js"

    def payload(self):
        return {"groups": [
            {"label": "Banking 80%", "weight": 80, "groups": [
                {"label": "ACME 50%", "weight": 50, "date": "30-11-2026"},
                {"label": "BETA 30%", "weight": 30, "date": "30-11-2026"},
            ]},
            {"label": "Automobile 20%", "weight": 20, "groups": [
                {"label": "GAMMA 20%", "weight": 20, "date": "30-11-2026"},
            ]},
        ]}

    def wrapped(self, payload=None, index="NIFTY 100"):
        content = json.dumps(payload or self.payload()).replace("]}", ",]}")
        return (f'modelDataAvailable({content},{{ label: "{index} ",file: "official.jsonp "}});').encode()

    def parse(self, content=None, fetched_on="2026-12-16", members=None):
        return parse_sector_chart(content or self.wrapped(), self.item, "Nifty 100",
                                  self.page_url, self.data_url, fetched_on, members)

    def test_full_dated_weights_and_both_source_links(self):
        data = self.parse(members={"holdings": [{"name": "Acme Bank Ltd.", "symbol": "ACME"},
                                                  {"name": "Beta Bank Ltd.", "symbol": "BETA"},
                                                  {"name": "Gamma Motors Ltd.", "symbol": "GAMMA"}]})
        self.assertEqual(data["stock_count"], 3)
        self.assertEqual(data["weight_coverage"], 100)
        self.assertEqual(data["holdings"][0]["name"], "Acme Bank Ltd.")
        self.assertEqual(data["as_of"], "2026-11-30")
        self.assertEqual(data["data_url"], self.data_url)
        self.assertEqual(data["source_url"], self.page_url)
        self.assertEqual(data["sectors"][0]["weight"], 80)
        self.assertEqual(data["sectors"][0]["count"], 2)

    def test_rejects_wrong_index_mixed_dates_duplicates_and_inconsistent_weights(self):
        bad = []
        mixed = self.payload()
        mixed["groups"][0]["groups"][0]["date"] = "31-10-2026"
        bad.append(self.wrapped(mixed))
        duplicate = self.payload()
        duplicate["groups"][0]["groups"][1]["label"] = "ACME 30%"
        bad.append(self.wrapped(duplicate))
        inconsistent = self.payload()
        inconsistent["groups"][0]["groups"][0]["weight"] = 49
        bad.append(self.wrapped(inconsistent))
        bad += [self.wrapped(index="NIFTY 200"), self.wrapped() + b"unexpectedCode();"]
        for content in bad:
            with self.subTest(content=content):
                with self.assertRaises(ValueError):
                    self.parse(content)

    def test_rejects_missing_weight_coverage_and_outdated_or_future_dates(self):
        incomplete = self.payload()
        incomplete["groups"].pop()
        with self.assertRaises(ValueError):
            self.parse(self.wrapped(incomplete))
        for fetched_on in ["2026-11-29", "2027-03-01"]:
            with self.subTest(fetched_on=fetched_on), self.assertRaises(ValueError):
                self.parse(fetched_on=fetched_on)

    def test_trailing_comma_cleanup_does_not_change_quoted_labels(self):
        self.assertEqual(strip_trailing_commas('{"label":"x,]", "rows":[1,],}'),
                         '{"label":"x,]", "rows":[1]}')

    def test_live_source_is_derived_from_the_verified_official_page(self):
        html = (b'<input id="hdnSet" value="Nifty 100">'
                b'<a href="/IndexConstituent/ind_nifty100list.csv">Index Constituent</a>')
        csv = (b'Company Name,Industry,Symbol\nAcme Bank,Banking,ACME\n'
               b'Beta Bank,Banking,BETA\nGamma Motors,Automobile,GAMMA\n')
        with patch("composition_tracker.official_get", side_effect=[html, csv, self.wrapped()]) as get:
            data = fetch_constituent_file(self.item, self.page_url, "2026-12-16")
        self.assertEqual(get.call_args.args, (self.data_url,))
        self.assertEqual(data["completeness"], "full")
        self.assertEqual(data["holdings"][0]["name"], "Acme Bank")

    def test_keeps_valid_weights_when_new_refresh_fails_or_goes_backwards(self):
        old = self.parse()
        failed = {"source_type": "official_nse_indices_constituent_csv", "completeness": "constituents"}
        older = copy.deepcopy(old)
        older["as_of"] = "2026-10-30"
        for new in [failed, None, older]:
            chosen = choose_composition_snapshot(new, old)
            self.assertEqual(chosen["as_of"], "2026-11-30")
            self.assertEqual(chosen["holdings"], old["holdings"])
            self.assertTrue(chosen["retained_previous_snapshot"])
        newer = copy.deepcopy(old)
        newer["as_of"] = "2026-12-31"
        self.assertIs(choose_composition_snapshot(newer, old), newer)


if __name__ == "__main__":
    unittest.main()
