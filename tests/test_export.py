from contextlib import redirect_stdout, redirect_stderr
from datetime import date
from io import StringIO
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
import xml.etree.ElementTree as ET
import zipfile
from zoneinfo import ZoneInfo

from garmin_health_export.__main__ import main
from garmin_health_export.fit import MODULUS, decode
from garmin_health_export.heart import HeartStore, WorkoutIndex
from garmin_health_export.metrics import Activity, DeviceClock, FIT_EPOCH, Metrics, stamp
from garmin_health_export.sources import Report, Source
from garmin_health_export.workbook import SHEETS, sleep_offset

from .synthetic import START, activity, archive_bytes, monitoring, sample

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
CHART = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


def cell(archive, sheet, position):
    contents = ET.fromstring(archive.read(f"xl/worksheets/sheet{sheet}.xml"))
    item = contents.find(f".//{MAIN}c[@r='{position}']")
    if item is None:
        return None
    value = item.findtext(f"{MAIN}v")
    if item.get("t") == "s":
        strings = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        return "".join(strings[int(value)].itertext())
    return float(value) if value is not None else None


class FitTests(unittest.TestCase):
    def test_rollover_and_local_offset(self):
        start = FIT_EPOCH + (START - FIT_EPOCH) // MODULUS * MODULUS + MODULUS - 60
        with TemporaryDirectory() as temp:
            path = Path(temp) / "check.fit"
            path.write_bytes(monitoring(start=start, readings=4))
            report = Report()
            source = Source("fit", "test", path.stat().st_size, path=path)
            block = decode(source, set(), report)[0]
        self.assertEqual([row[0] for row in block.monitor.accepted], [start + n * 60 for n in range(4)])
        self.assertTrue(all(row[2] == -21600 for row in block.monitor.accepted))
        self.assertEqual(report.counts["short_wraps"], 1)

    def test_unanchored_and_unconfirmed_fragments(self):
        for anchor, closing in ((False, True), (True, False)):
            with self.subTest(anchor=anchor), TemporaryDirectory() as temp:
                path = Path(temp) / "check.fit"
                path.write_bytes(monitoring(anchor=anchor, closing=closing, readings=4))
                report = Report()
                block = decode(Source("fit", "test", path.stat().st_size, path=path), set(), report)[0]
                self.assertEqual(block.monitor.accepted, [])
                self.assertEqual(report.counts["short_omitted"], 4)

    def test_compressed_header_requires_a_full_timestamp(self):
        with TemporaryDirectory() as temp:
            path = Path(temp) / "activity.fit"
            path.write_bytes(activity())
            report = Report()
            block = decode(Source("fit", "test", path.stat().st_size, path=path), set(), report)[0]
        self.assertEqual(report.counts["activity_no_time"], 1)
        self.assertEqual(block.workouts[:2], [(START + 2400, 121), (START + 2405, 123)])


class CoverageTests(unittest.TestCase):
    def test_midnight_split_and_excluded_workout_gap(self):
        report = Report()
        store = HeartStore(":memory:", report)
        self.addCleanup(store.close)
        midnight = stamp("2026-01-11T00:00:00Z")
        metrics = Metrics()
        metrics.activities = [Activity(midnight + 85, midnight + 95, "Run", 125, 140, "Test")]
        samples = [(midnight - 60, 60), (midnight + 60, 120), (midnight + 90, 180), (midnight + 120, 100),
                   (midnight + 600, 60)]
        store.db.executemany("INSERT INTO monitor VALUES (?, ?, 0, 0)", samples)
        store.summarize(metrics, DeviceClock(ZoneInfo("UTC"), []))
        first = store.days[date(2026, 1, 10)]["Non-workout"]
        second = store.days[date(2026, 1, 11)]["Non-workout"]
        self.assertEqual((first.seconds, second.seconds), (60, 60))
        self.assertEqual((first.bpm_seconds, second.bpm_seconds), (60 * 75, 60 * 105))
        self.assertEqual((first.samples, second.samples), (1, 3))
        self.assertIsNone(first.mean(1800))
        self.assertEqual(report.counts["monitor_in_workout"], 1)

    def test_sleep_offset_requires_nearby_matching_monitor_samples(self):
        store = HeartStore(":memory:", Report())
        self.addCleanup(store.close)
        store.db.executemany("INSERT INTO monitor VALUES (?, ?, ?, 0)",
                             [(START - 60, 60, -21600), (START + 60, 61, -21600), (START + 120, 62, -18000)])
        self.assertEqual(sleep_offset(store, START), -21600)
        self.assertIsNone(sleep_offset(store, START + 90))
        self.assertIsNone(sleep_offset(store, START + 1800))

    def test_daylight_saving_repeated_wall_time(self):
        report = Report()
        store = HeartStore(":memory:", report)
        self.addCleanup(store.close)
        zone = DeviceClock(ZoneInfo("America/Chicago"), [])
        end = stamp("2026-11-01T07:00:00Z")
        store.db.executemany("INSERT INTO monitor VALUES (?, ?, NULL, 0)", [(end - 60, 70), (end, 80)])
        store.summarize(Metrics(), zone)
        first, _ = zone.local(end - 60)
        second, _ = zone.local(end)
        self.assertEqual((first.hour, second.hour), (1, 1))
        self.assertNotEqual(first.utcoffset(), second.utcoffset())
        self.assertEqual(store.days[first.date()]["Non-workout"].bpm_seconds, 4500)

    def test_offset_evidence_conflict(self):
        clock = DeviceClock(None, [(START, START + 180, -21600), (START + 60, START + 120, -18000)])
        self.assertEqual(clock.local(START + 30)[1], "Device offset")
        self.assertEqual(clock.local(START + 90)[1], "UTC fallback")
        self.assertEqual(clock.local(START + 90, -18000)[1], "Device offset")

    def test_accepted_auto_session_is_limited_to_approved_interval(self):
        from garmin_health_export.fit import FitActivity
        metrics = Metrics()
        metrics.autos = [Activity(START + 30, START + 200, "Accepted", None, None, "Test")]
        allowed = Activity(START, START + 220, "Generic", None, None, "Test")
        rejected = Activity(START + 800, START + 1000, "Generic", None, None, "Test")
        report = Report()
        index = WorkoutIndex(metrics, {0: FitActivity([allowed, rejected], True)}, report)
        self.assertEqual(report.counts["unapproved_auto_sessions"], 1)
        self.assertFalse(index.intersects(START, START + 29))
        self.assertTrue(index.intersects(START + 30, START + 30))
        self.assertIsNone(index.identify(0, START + 201)[0])


class WorkbookTests(unittest.TestCase):
    def run_export(self, root, output, *extra):
        log = StringIO()
        with redirect_stdout(log), redirect_stderr(log):
            code = main(["--input", str(root), "--output", str(output), *extra])
        self.assertEqual(code, 0, log.getvalue())
        return log.getvalue()

    def test_nested_export_charts_units_privacy_and_gaps(self):
        with TemporaryDirectory() as temp:
            root = Path(temp) / "sample.zip"
            sample(root)
            output = Path(temp) / "test.xlsx"
            log = self.run_export(root, output)
            self.assertIn("37 workout and 81 non-workout", log)
            self.assertIn("Skipped 1 unreadable", log)
            with zipfile.ZipFile(output) as archive:
                workbook = ET.fromstring(archive.read("xl/workbook.xml"))
                self.assertEqual(tuple(x.get("name") for x in workbook.findall(f".//{MAIN}sheet")), SHEETS)
                self.assertEqual(cell(archive, 2, "D7"), 37)
                self.assertEqual(cell(archive, 2, "G7"), 81)
                self.assertEqual(cell(archive, 3, "B7"), 53)
                self.assertIsNone(cell(archive, 3, "B8"))
                self.assertEqual(cell(archive, 3, "C9"), "Current-day fallback")
                self.assertAlmostEqual(cell(archive, 4, "D7"), 24600 / 3600)
                self.assertAlmostEqual(cell(archive, 4, "J7"), 1 / 3)
                self.assertEqual(cell(archive, 5, "B7"), 8400)
                self.assertIsNone(cell(archive, 5, "B8"))
                self.assertEqual(cell(archive, 5, "B9"), 0)
                self.assertEqual(cell(archive, 6, "B7"), "Cycling")
                self.assertEqual(cell(archive, 6, "B8"), "Running")
                self.assertIn(b"<f>24*(B7-A7)</f>", archive.read("xl/worksheets/sheet4.xml"))
                self.assertIn(b"<f>D7</f>", archive.read("xl/worksheets/sheet6.xml"))
                chart_names = [name for name in archive.namelist() if name.startswith("xl/charts/chart")]
                self.assertEqual(len(chart_names), 8)
                for name in chart_names:
                    chart = ET.fromstring(archive.read(name))
                    display = chart.find(f".//{CHART}dispBlanksAs")
                    if display is not None:
                        self.assertEqual(display.get("val"), "gap")
                self.assertNotIn(b"12345678901", archive.read("xl/sharedStrings.xml"))
                self.assertNotIn(b"sample@example.invalid", archive.read("xl/sharedStrings.xml"))

    def test_directory_input_corrupt_archives_and_missing_metrics(self):
        with TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "misspelled-record.dat").write_bytes(activity())
            (root / "bad.zip").write_bytes(b"PK\x03\x04 corrupted")
            good_zip = root / "ok.zip"
            good_zip.write_bytes(archive_bytes({"copy.fit": activity(), "another-bad.zip": b"bad"}))
            output = root / "test.xlsx"
            log = self.run_export(root, output, "--hr-detail-days", "0")
            self.assertIn("37 workout and 0 non-workout", log)
            self.assertIn("Skipped 2 unreadable", log)
            with zipfile.ZipFile(output) as archive:
                self.assertIn("No", cell(archive, 5, "A7"))
                self.assertIsNone(cell(archive, 2, "AD7"))

    def test_large_detail_window_omits_detail_but_keeps_daily_workout(self):
        with TemporaryDirectory() as temp:
            root = Path(temp) / "sample.zip"
            sample(root)
            output = Path(temp) / "test.xlsx"
            with patch("garmin_health_export.heart.DETAIL_LIMIT", 10), patch("garmin_health_export.workbook.DETAIL_LIMIT", 10):
                log = self.run_export(root, output)
            self.assertIn("118 raw HR rows", log)
            with zipfile.ZipFile(output) as archive:
                self.assertEqual(cell(archive, 2, "D7"), 37)
                self.assertIsNone(cell(archive, 2, "AD7"))

    def test_activity_summary_fallback_only(self):
        from json import dumps
        with TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "sample_summarizedActivities.json").write_text(dumps([{
                "summarizedActivitiesExport": [{"startTimeGmt": START * 1000,
                                                "elapsedDuration": 180000, "activityType": "running",
                                                "avgHr": 135, "maxHr": 147}]
            }]), encoding="utf-8")
            output = root / "test.xlsx"
            self.run_export(root, output, "--timezone", "UTC")
            with zipfile.ZipFile(output) as archive:
                self.assertEqual(cell(archive, 2, "X7"), 135)
                self.assertIsNone(cell(archive, 2, "B7"))
                self.assertIn(b"scatterChart", archive.read("xl/charts/chart1.xml"))


if __name__ == "__main__":
    unittest.main()
