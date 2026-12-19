"""Unit tests for address cleaning, parsing, validation, and Excel export."""

from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from src.exporter import export_to_excel
from src.parser import clean_address, clean_dataframe


class TestAddressParser(unittest.TestCase):
    def test_standard_lowercase_address_resolves_cleanly(self) -> None:
        raw = (
            "flat 402, sunrise apts, mg rd, near metro station, "
            "andheri west, mumbai, maharashtra 400058"
        )
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.status, "Resolved")
        self.assertEqual(res.city, "Mumbai")
        self.assertEqual(res.state, "Maharashtra")
        self.assertEqual(res.pin_code, "400058")
        self.assertEqual(res.landmark, "Near Metro Station")
        self.assertEqual(res.locality, "Andheri West")
        self.assertIn("MG Road", res.street_line)
        self.assertEqual(res.confidence_score, 100)

    def test_uppercase_abbreviated_state_and_spaced_pin(self) -> None:
        raw = "12/B,  LAKSHMI  NAGAR,,  1ST CROSS ST.,  INDIRANAGAR,  BANGALORE,  KA - 560 038"
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.city, "Bengaluru")
        self.assertEqual(res.state, "Karnataka")
        self.assertEqual(res.pin_code, "560038")
        self.assertIn("1st Cross Street", res.street_line)
        self.assertEqual(res.locality, "Indiranagar")

    def test_no_comma_inline_address_with_hyphen_pin(self) -> None:
        raw = "b-204 shivam residency opp. city mall sg highway ahmedabad gujarat 380-015"
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.city, "Ahmedabad")
        self.assertEqual(res.state, "Gujarat")
        self.assertEqual(res.pin_code, "380015")
        self.assertIn("B-204", res.street_line)
        self.assertIn("SG Highway", res.street_line)

    def test_city_aliases_and_state_typo(self) -> None:
        cases = [
            ("101, Marine Drive, Bombay, MH 400020", "Mumbai", "Maharashtra", "400020"),
            ("22, Anna Salai, Madras, TN 600032", "Chennai", "Tamil Nadu", "600032"),
            ("99, Lake Gardens, Cal, WB 700045", "Kolkata", "West Bengal", "700045"),
            ("14, Sector 14, Gurgaon, HR 122001", "Gurugram", "Haryana", "122001"),
            ("501, Koregaon Park, Pune, Maharastra 411001", "Pune", "Maharashtra", "411001"),
        ]
        for raw, exp_city, exp_state, exp_pin in cases:
            with self.subTest(raw=raw):
                res = clean_address(raw)
                self.assertFalse(res.needs_review, msg=res.review_reasons)
                self.assertEqual(res.city, exp_city)
                self.assertEqual(res.state, exp_state)
                self.assertEqual(res.pin_code, exp_pin)

    def test_infers_state_from_city_and_handles_city_states(self) -> None:
        res_pune = clean_address("205, Silver Oak Heights, Viman Nagar, Pune, 411014")
        self.assertFalse(res_pune.needs_review)
        self.assertEqual(res_pune.state, "Maharashtra")

        res_new_delhi = clean_address("78-A, Connaught Place, New Delhi 110001")
        self.assertFalse(res_new_delhi.needs_review)
        self.assertEqual(res_new_delhi.city, "New Delhi")
        self.assertEqual(res_new_delhi.state, "Delhi")

        res_delhi = clean_address("B-7/2, Vasant Vihar, Delhi - 110057")
        self.assertFalse(res_delhi.needs_review)
        self.assertEqual(res_delhi.city, "Delhi")
        self.assertEqual(res_delhi.state, "Delhi")

    def test_labeled_pin_and_country_suffix_and_semicolon_landmark(self) -> None:
        res1 = clean_address("12, FC Road, Shivajinagar, Pune, MH, PIN: 411004")
        self.assertFalse(res1.needs_review)
        self.assertEqual(res1.pin_code, "411004")

        res2 = clean_address("34, MG Rd, Kochi, Kerala 682016, India")
        self.assertFalse(res2.needs_review)
        self.assertEqual(res2.city, "Kochi")
        self.assertEqual(res2.pin_code, "682016")

        res3 = clean_address("401, Al-Noor Mansion, Colaba, Mumbai, MH 400005; near Taj Hotel")
        self.assertFalse(res3.needs_review)
        self.assertEqual(res3.landmark, "Near Taj Hotel")
        self.assertEqual(res3.pin_code, "400005")

    def test_invalid_and_missing_pin_codes_flagged(self) -> None:
        short_pin = clean_address("45, Linking Rd, Bandra (W), Mumbai, Maharashtra, 40005")
        self.assertTrue(short_pin.needs_review)
        self.assertEqual(short_pin.pin_code, "")
        self.assertTrue(any("length" in r for r in short_pin.review_reasons))

        long_pin = clean_address("12, Jubilee Hills, Hyderabad, Telangana 5000339")
        self.assertTrue(long_pin.needs_review)
        self.assertEqual(long_pin.pin_code, "")

        zero_pin = clean_address("PO Box 42, Unknown Street, 000000")
        self.assertTrue(zero_pin.needs_review)
        self.assertEqual(zero_pin.pin_code, "")

        missing_pin = clean_address("Flat 9B, Tower 3, DLF Phase 2, Gurugram")
        self.assertTrue(missing_pin.needs_review)
        self.assertIn("Missing PIN code", missing_pin.review_reasons)

    def test_pin_state_mismatch_flagged(self) -> None:
        res = clean_address("210, MG Road, Mumbai, KA 400001")
        self.assertTrue(res.needs_review)
        self.assertTrue(any("PIN/State mismatch" in r for r in res.review_reasons))

    def test_empty_placeholder_and_non_string_inputs(self) -> None:
        for val in ["", "   ", None, float("nan"), "TBD / same as above"]:
            with self.subTest(val=val):
                res = clean_address(val)
                self.assertTrue(res.needs_review)
                self.assertEqual(res.status, "Needs Review")
                self.assertEqual(res.confidence_score, 0)

    def test_clean_dataframe_and_excel_export(self) -> None:
        df = pd.DataFrame(
            {
                "record_id": ["1", "2", "3"],
                "raw_address": [
                    "Plot 88, Baner Rd, Pune, MH 411045",
                    "108, Ashok Nagar",
                    "210, MG Road, Mumbai, KA 400001",
                ],
            }
        )
        cleaned, summary = clean_dataframe(df)
        self.assertEqual(summary["total_records"], 3)
        self.assertEqual(summary["resolved_count"], 1)
        self.assertEqual(summary["needs_review_count"], 2)
        self.assertAlmostEqual(summary["resolution_rate_pct"], 33.3, places=1)

        with tempfile.TemporaryDirectory() as tmp:
            out_path = Path(tmp) / "report.xlsx"
            export_to_excel(cleaned, summary, out_path, source_label="unit_test.csv")
            self.assertTrue(out_path.exists())

            wb = load_workbook(out_path)
            self.assertEqual(wb.sheetnames, ["Summary", "Cleaned Addresses", "Needs Review"])
            self.assertEqual(wb["Cleaned Addresses"].max_row, 4)  # header + 3 rows
            self.assertEqual(wb["Needs Review"].max_row, 3)  # header + 2 flagged rows

    def test_missing_address_column_raises_key_error(self) -> None:
        df = pd.DataFrame({"wrong_col": ["abc"]})
        with self.assertRaises(KeyError):
            clean_dataframe(df, address_column="raw_address")


if __name__ == "__main__":
    unittest.main()
