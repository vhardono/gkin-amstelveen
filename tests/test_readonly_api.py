import os
import sys
import unittest
from datetime import date

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from readonly_api import (
    extract_api_token,
    is_valid_api_token,
    row_applies_to_date,
    sanitize_row,
)


class TokenTests(unittest.TestCase):
    def test_bearer_header(self):
        self.assertEqual(extract_api_token("Bearer abc123", ""), "abc123")

    def test_x_api_token_header_wins(self):
        self.assertEqual(extract_api_token("Bearer abc", "xyz"), "xyz")

    def test_no_token(self):
        self.assertEqual(extract_api_token("", ""), "")
        self.assertEqual(extract_api_token("Basic abc", ""), "")

    def test_valid_token(self):
        self.assertTrue(is_valid_api_token("secret", "secret"))
        self.assertFalse(is_valid_api_token("wrong", "secret"))

    def test_disabled_when_no_expected_token(self):
        self.assertFalse(is_valid_api_token("secret", ""))
        self.assertFalse(is_valid_api_token("", "secret"))


class RowAppliesTests(unittest.TestCase):
    service = date(2026, 12, 20)

    def test_event_date_match(self):
        row = {"event_date": "2026-12-20"}
        self.assertTrue(row_applies_to_date(row, self.service))

    def test_event_date_mismatch(self):
        row = {"event_date": "2026-12-27"}
        self.assertFalse(row_applies_to_date(row, self.service))

    def test_inside_window(self):
        row = {"first_date": "2026-12-13", "last_date": "2026-12-20"}
        self.assertTrue(row_applies_to_date(row, self.service))

    def test_before_window(self):
        row = {"first_date": "2026-12-27", "last_date": "2027-01-03"}
        self.assertFalse(row_applies_to_date(row, self.service))

    def test_after_window(self):
        row = {"first_date": "2026-12-06", "last_date": "2026-12-13"}
        self.assertFalse(row_applies_to_date(row, self.service))

    def test_no_dates_applies(self):
        self.assertTrue(row_applies_to_date({}, self.service))

    def test_past_event_date_inside_announcement_window(self):
        # Overlijdensbericht: event_date is the date of death, the
        # first/last window is the Sundays it is announced.
        row = {
            "event_date": "2026-12-08",
            "first_date": "2026-12-20",
            "last_date": "2026-12-27",
        }
        self.assertTrue(row_applies_to_date(row, date(2026, 12, 20)))
        self.assertTrue(row_applies_to_date(row, date(2026, 12, 27)))
        self.assertFalse(row_applies_to_date(row, date(2026, 12, 13)))


class SanitizeRowTests(unittest.TestCase):
    def test_local_paths_excluded(self):
        row = {
            "row_index": 3,
            "nl_title": "Flyer",
            "first_date": "2026-12-13",
            "last_date": "2026-12-20",
            "image_url": "/mededelingen-image/2026/3/flyer.png",
            "image_path": "/data/images/flyer.png",
            "images": [{"filename": "flyer.png", "path": "/data/images/flyer.png"}],
        }
        clean = sanitize_row(row, date(2026, 12, 20))
        self.assertNotIn("image_path", clean)
        self.assertNotIn("images", clean)
        self.assertTrue(clean["has_image"])
        self.assertTrue(clean["applies_to_service"])
        self.assertEqual(clean["nl_title"], "Flyer")


if __name__ == "__main__":
    unittest.main()
