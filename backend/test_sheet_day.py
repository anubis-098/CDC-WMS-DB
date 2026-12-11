from datetime import date, datetime
from unittest import TestCase, main
from unittest.mock import patch
from zoneinfo import ZoneInfo

import main as backend

BANGKOK = ZoneInfo("Asia/Bangkok")


class SheetDayTests(TestCase):
    def test_night_shift_uses_next_days_sheet(self):
        with patch.object(backend, "SHEET_DAY_START_HOUR", 21):
            self.assertEqual(backend.current_app_date(datetime(2026, 12, 10, 20, 59, tzinfo=BANGKOK)), date(2026, 12, 10))
            self.assertEqual(backend.current_app_date(datetime(2026, 12, 10, 21, 0, tzinfo=BANGKOK)), date(2026, 12, 11))
            self.assertEqual(backend.current_app_date(datetime(2026, 12, 11, 0, 30, tzinfo=BANGKOK)), date(2026, 12, 11))
            self.assertEqual(backend.current_app_date(datetime(2026, 12, 31, 22, 0, tzinfo=BANGKOK)), date(2027, 1, 1))

    def test_midnight_when_disabled(self):
        with patch.object(backend, "SHEET_DAY_START_HOUR", 0):
            self.assertEqual(backend.current_app_date(datetime(2026, 12, 10, 23, 0, tzinfo=BANGKOK)), date(2026, 12, 10))

    def test_seconds_until_switch(self):
        with patch.object(backend, "SHEET_DAY_START_HOUR", 21):
            self.assertEqual(backend.seconds_until_next_sheet_day(datetime(2026, 12, 10, 20, 0, tzinfo=BANGKOK)), 3600)
            self.assertEqual(backend.seconds_until_next_sheet_day(datetime(2026, 12, 10, 21, 0, tzinfo=BANGKOK)), 24 * 3600)

    def test_sheet_names_with_trailing_space_and_odd_case(self):
        names = ["01 Dec 2026", "10 Dec 2026", "11 Dec 2026 ", "12 Dec 2026 ", "20 NoV 2026 "]
        self.assertEqual(backend.parse_dated_sheet_name("11 Dec 2026 "), date(2026, 12, 11))
        self.assertEqual(backend.parse_dated_sheet_name("20 NoV 2026 "), date(2026, 11, 20))
        self.assertEqual([n for n in names if backend.parse_dated_sheet_name(n) is None], [])


if __name__ == "__main__":
    main()
