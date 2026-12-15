"""Run from the project folder with python -m unittest. No Desktop connection required."""
import unittest

import pull_data as app


class DateRules(unittest.TestCase):
    def setUp(self):
        _, self.items = app.load(app.CFG)

    def panel(self, key, rows, checks=(), end="2026-12-14"):
        spec = self.items[key]
        raw = []
        for layout, data in (("source", rows), ("check", checks)):
            raw.extend(app.normalize(spec, layout, data, "2024-01-01", "2026-12-14"))
        for row in raw:
            row.update(version=1, collected_utc="2026-12-15")
        frame = app.annotate({key: spec}, raw, end)
        return app.make_panel({key: spec}, frame, "2024-12-15", end)

    def test_absolute_gap(self):
        for day, expected in [(5, False), (9, True), (10, True), (11, True), (12, False)]:
            self.assertEqual(app.within_one_day("2025-01-10", f"2025-01-{day:02}"), expected)
        self.assertFalse(app.within_one_day("2025-01-10", None))

    def test_daily_zero_preserved(self):
        p = self.panel("vix", [{"date": "2025-01-02", "PX_LAST": 0.0}])
        self.assertEqual(p.vix.tolist(), [0.0])

    def test_publication_day_and_holiday(self):
        p = self.panel("WALCL", [{"date": "2024-12-18", "PX_LAST": 1},
                                 {"date": "2025-12-24", "PX_LAST": 2}])
        self.assertEqual(p.WALCL.tolist(), [1])
        self.assertEqual(str(p.Date.iloc[0].date()), "2024-12-19")

    def test_eastern_date_and_unknown_period(self):
        key = "new_export_orders_chinese_pmi"
        rows = [{"date": d, "PX_LAST": 1} for d in
                ["2024-12-31", "2025-01-31", "2026-02-28", "2026-08-15"]]
        p = self.panel(key, rows)
        self.assertEqual(p.Date.dt.strftime("%Y-%m-%d").tolist(), ["2024-12-30"])
        jobs = app.plan({key: self.items[key]}, [], [], "2024-12-30", "2024-12-30", False)
        self.assertEqual(jobs[0][2:], ("2024-12-31", "2024-12-31"))

    def test_cache_cannot_bypass_calendar(self):
        r = self.items["WRESBAL"]
        # Simulate a legacy cache containing an unchecked level.
        raw = app.normalize(dict(r, kind="index"), "source",
                            [{"date": "2025-12-24", "PX_LAST": 1}], "2025-12-24", "2025-12-24")
        frame = app.annotate({r["id"]: r}, raw, "2025-12-31")
        self.assertFalse(frame.release_verified.any())

    def test_effr_skips_weekend(self):
        p = self.panel("DFF", [{"date": "2024-12-19", "PX_LAST": 1},
                               {"date": "2024-12-20", "PX_LAST": 2}])
        self.assertEqual(p.DFF.tolist(), [1])
        self.assertEqual(str(p.Date.iloc[0].date()), "2024-12-20")

    def test_direct_needs_exact_confirmation(self):
        rows = [{"date": "2024-12-31", "ECO_RELEASE_DT": "2025-01-15", "ACTUAL_RELEASE": 1}]
        for day, value in [("2025-01-14", 1), ("2025-01-15", 2), ("2025-01-15", 1)]:
            p = self.panel("cpi_yoy", rows, [{"date": day, "ACTUAL_RELEASE": value}])
            self.assertEqual(len(p), int(day == "2025-01-15" and value == 1))
        self.assertTrue(self.panel("cpi_yoy", rows).empty)

    def test_no_unsupported_requests(self):
        jobs = app.plan(self.items, [], [], "2024-12-15", "2026-12-14", False)
        ids = {job[0]["id"] for job in jobs}
        self.assertFalse(ids.intersection({"CitiInflation", "DRSDCILM", "M2SL", "us_credit_standards"}))
        self.assertEqual(ids, set(self.items))
        subset = {k: v for k, v in self.items.items() if v["kind"] == "calendar"}
        self.assertFalse(app.plan(subset, [], [], "2027-02-01", "2027-02-02", False))


if __name__ == "__main__":
    unittest.main()
