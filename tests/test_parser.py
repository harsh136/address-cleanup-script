import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from src.excel_export import export_excel
from src.parser import clean_address, clean_dataframe


class TestAddressParser(unittest.TestCase):
    def test_lowercase_with_landmark(self):
        raw = (
            "flat 402, sunrise apts, mg rd, near metro station, "
            "andheri west, mumbai, maharashtra 400058"
        )
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.city, "Mumbai")
        self.assertEqual(res.state, "Maharashtra")
        self.assertEqual(res.pin_code, "400058")
        self.assertEqual(res.landmark, "Near Metro Station")
        self.assertEqual(res.locality, "Andheri West")
        self.assertIn("MG Road", res.street_line)
        self.assertEqual(res.confidence_score, 100)

    def test_caps_double_commas_and_spaced_pin(self):
        raw = "12/B,  LAKSHMI  NAGAR,,  1ST CROSS ST.,  INDIRANAGAR,  BANGALORE,  KA - 560 038"
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.city, "Bengaluru")
        self.assertEqual(res.state, "Karnataka")
        self.assertEqual(res.pin_code, "560038")
        self.assertIn("1st Cross Street", res.street_line)
        self.assertEqual(res.locality, "Indiranagar")

    def test_no_commas_and_hyphen_pin(self):
        raw = "b-204 shivam residency opp. city mall sg highway ahmedabad gujarat 380-015"
        res = clean_address(raw)
        self.assertFalse(res.needs_review)
        self.assertEqual(res.city, "Ahmedabad")
        self.assertEqual(res.state, "Gujarat")
        self.assertEqual(res.pin_code, "380015")
        self.assertIn("B-204", res.street_line)
        self.assertIn("SG Highway", res.street_line)
        self.assertNotIn("Opposite.", res.street_line)

    def test_aliases_and_state_typo(self):
        cases = [
            ("101, Marine Drive, Bombay, MH 400020", "Mumbai", "Maharashtra", "400020"),
            ("22, Anna Salai, Madras, TN 600032", "Chennai", "Tamil Nadu", "600032"),
            ("99, Lake Gardens, Cal, WB 700045", "Kolkata", "West Bengal", "700045"),
            ("14, Sector 14, Gurgaon, HR 122001", "Gurugram", "Haryana", "122001"),
            ("501, Koregaon Park, Pune, Maharastra 411001", "Pune", "Maharashtra", "411001"),
        ]
        for raw, city, state, pin in cases:
            with self.subTest(raw=raw):
                res = clean_address(raw)
                self.assertFalse(res.needs_review, msg=res.review_reasons)
                self.assertEqual(res.city, city)
                self.assertEqual(res.state, state)
                self.assertEqual(res.pin_code, pin)

    def test_state_inference_and_delhi(self):
        r1 = clean_address("205, Silver Oak Heights, Viman Nagar, Pune, 411014")
        self.assertFalse(r1.needs_review)
        self.assertEqual(r1.state, "Maharashtra")

        r2 = clean_address("78-A, Connaught Place, New Delhi 110001")
        self.assertFalse(r2.needs_review)
        self.assertEqual(r2.city, "New Delhi")
        self.assertEqual(r2.state, "Delhi")

        r3 = clean_address("B-7/2, Vasant Vihar, Delhi - 110057")
        self.assertFalse(r3.needs_review)
        self.assertEqual(r3.cleaned_address, "B-7/2, Vasant Vihar, Delhi 110057")

    def test_labeled_pin_india_suffix_and_semicolon(self):
        r1 = clean_address("12, FC Road, Shivajinagar, Pune, MH, PIN: 411004")
        self.assertFalse(r1.needs_review)
        self.assertEqual(r1.pin_code, "411004")

        r2 = clean_address("34, MG Rd, Kochi, Kerala 682016, India")
        self.assertFalse(r2.needs_review)
        self.assertEqual(r2.pin_code, "682016")

        r3 = clean_address("401, Al-Noor Mansion, Colaba, Mumbai, MH 400005; near Taj Hotel")
        self.assertFalse(r3.needs_review)
        self.assertEqual(r3.landmark, "Near Taj Hotel")

    def test_bad_and_missing_pins(self):
        r_short = clean_address("45, Linking Rd, Bandra (W), Mumbai, Maharashtra, 40005")
        self.assertTrue(r_short.needs_review)
        self.assertEqual(r_short.pin_code, "")

        r_long = clean_address("12, Jubilee Hills, Hyderabad, Telangana 5000339")
        self.assertTrue(r_long.needs_review)
        self.assertEqual(r_long.pin_code, "")

        r_zero = clean_address("PO Box 42, Unknown Street, 000000")
        self.assertTrue(r_zero.needs_review)
        self.assertEqual(r_zero.pin_code, "")

        r_missing = clean_address("Flat 9B, Tower 3, DLF Phase 2, Gurugram")
        self.assertTrue(r_missing.needs_review)
        self.assertIn("Missing PIN code", r_missing.review_reasons)

    def test_pin_state_mismatch(self):
        res = clean_address("210, MG Road, Mumbai, KA 400001")
        self.assertTrue(res.needs_review)
        self.assertTrue(any("PIN/State mismatch" in r for r in res.review_reasons))

    def test_blank_and_placeholder_values(self):
        for val in ["", "   ", None, float("nan"), "TBD / same as above", "same as billing address"]:
            with self.subTest(val=val):
                res = clean_address(val)
                self.assertTrue(res.needs_review)
                self.assertEqual(res.confidence_score, 0)

    def test_excel_errors_and_phone_only(self):
        for val, snippet in [
            ("#REF!", "Excel error"),
            ("#N/A", "Excel error"),
            ("1.23E+10", "scientific notation"),
            ("+91 98201 12345", "Phone number"),
            ("9876543210", "Phone number"),
        ]:
            with self.subTest(val=val):
                res = clean_address(val)
                self.assertTrue(res.needs_review)
                self.assertTrue(any(snippet in r for r in res.review_reasons))

    def test_dataframe_and_excel_export(self):
        df = pd.DataFrame(
            {
                "order_id": ["ORD-1", "ORD-2", "ORD-3"],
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

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "out.xlsx"
            export_excel(cleaned, summary, out, source_name="test.csv")
            wb = load_workbook(out)
            self.assertEqual(wb.sheetnames, ["Summary", "Cleaned Addresses", "Needs Review"])
            self.assertEqual(wb["Cleaned Addresses"].max_row, 4)
            self.assertEqual(wb["Needs Review"].max_row, 3)

    def test_missing_column_raises(self):
        with self.assertRaises(KeyError):
            clean_dataframe(pd.DataFrame({"wrong_col": ["abc"]}))


if __name__ == "__main__":
    unittest.main()
