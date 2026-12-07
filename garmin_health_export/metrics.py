"""Normalize Garmin daily summaries, sleep, VO2 estimates and recorded activities."""

from bisect import bisect_right
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta, timezone
import json
import math
import re

from .sources import JSON_LIMIT

UTC = timezone.utc
DAY = 86400
FIT_EPOCH = 631065600


def number(value, minimum=0, maximum=1e12):
    if isinstance(value, (int, float)) and not isinstance(value, bool) and minimum <= value <= maximum:
        return value
    return None


def bpm(value):
    return number(value, 1, 254)


def calendar_date(value):
    try:
        return date.fromisoformat(value)
    except (TypeError, ValueError):
        return None


def stamp(value):
    """Convert GMT strings or Unix seconds/milliseconds to integer Unix seconds."""
    if isinstance(value, str):
        try:
            parsed = datetime.fromisoformat(value)
            value = (parsed if parsed.tzinfo else parsed.replace(tzinfo=UTC)).timestamp()
        except (OverflowError, OSError, ValueError):
            return None
    value = number(value, FIT_EPOCH, 253402214399000)
    if value is None:
        return None
    if value >= 1e11:
        value /= 1000
    return round(value) if FIT_EPOCH <= value <= 253402214399 else None


def wall_offset(value):
    if isinstance(value, (int, float)) and abs(value) <= 14 * 3600 and value % 60 == 0:
        return int(value)
    return None


def offset_pair(utc, local):
    if utc is None or local is None:
        return None
    return wall_offset(local - utc)


def label(value, default="Unknown"):
    if isinstance(value, str) and re.fullmatch(r"[a-zA-Z][a-zA-Z0-9 _-]{0,39}", value):
        return value.replace("_", " ").title()
    return default


@dataclass(frozen=True)
class Activity:
    start: int
    end: int
    sport: str
    average: float | None
    maximum: float | None
    source: str
    offset: int | None = None


@dataclass(frozen=True)
class Sleep:
    start: int | None
    end: int | None
    start_offset: int | None
    end_offset: int | None
    stages: tuple
    score: float | None
    nap_hours: float | None


@dataclass
class Metrics:
    resting: dict = field(default_factory=dict)
    steps: dict = field(default_factory=dict)
    sleep: dict = field(default_factory=dict)
    vo2: dict = field(default_factory=dict)
    activities: list = field(default_factory=list)
    autos: list = field(default_factory=list)
    offset_windows: list = field(default_factory=list)
    device_codes: dict = field(default_factory=dict)

    def import_source(self, source, report):
        if source.size > JSON_LIMIT:
            raise ValueError("JSON size limit")
        with source.open() as stream:
            records = json.load(stream)
        self.import_records(source.kind, records, report)

    def import_records(self, kind, records, report):
        if isinstance(records, dict):
            records = [records]
        if not isinstance(records, list):
            raise ValueError("expected a JSON object or array")
        for row in records:
            if not isinstance(row, dict):
                report.counts["invalid_json_records"] += 1
                continue
            if kind == "activities":
                activities = row.get("summarizedActivitiesExport", [row])
                if isinstance(activities, list):
                    for item in activities:
                        if isinstance(item, dict):
                            self.add_activity(item)
                continue
            if kind == "auto":
                self.add_auto(row)
                continue
            day = calendar_date(row.get("calendarDate"))
            if day is None:
                continue
            if kind == "daily":
                self.add_daily(day, row, report)
            elif kind == "sleep":
                self.add_sleep(day, row, report)
            elif kind == "vo2":
                self.add_vo2(day, row, report)

    def add_daily(self, day, row, report):
        version = number(row.get("version")) or 0
        final = bpm(row.get("restingHeartRate"))
        fallback = bpm(row.get("currentDayRestingHeartRate"))
        updated = stamp(row.get("restingHeartRateTimestamp")) or 0
        if final is not None or fallback is not None:
            rank = (final is not None, version, updated)
            quality = "Finalized" if final is not None else "Current-day fallback"
            keep(self.resting, day, rank, (final if final is not None else fallback, quality), report)
        steps = number(row.get("totalSteps"))
        goal = number(row.get("dailyStepGoal"), 1)
        if steps is not None:
            keep(self.steps, day, (version, goal is not None), (steps, goal), report)
        start = stamp(row.get("wellnessStartTimeGmt"))
        end = stamp(row.get("wellnessEndTimeGmt"))
        start_offset = offset_pair(start, stamp(row.get("wellnessStartTimeLocal")))
        end_offset = offset_pair(end, stamp(row.get("wellnessEndTimeLocal")))
        if start is not None and end is not None and start < end <= start + 2 * DAY:
            if start_offset is not None and start_offset == end_offset:
                self.offset_windows.append((start, end, start_offset))

    def add_sleep(self, day, row, report):
        start = stamp(row.get("sleepStartTimestampGMT"))
        end = stamp(row.get("sleepEndTimestampGMT"))
        if start is not None and end is not None and not start < end <= start + 2 * DAY:
            start = end = None
        offsets = (
            offset_pair(start, stamp(row.get("sleepStartTimestampLocal"))),
            offset_pair(end, stamp(row.get("sleepEndTimestampLocal"))),
        )
        stages = tuple(
            number(row.get(f"{stage}SleepSeconds"), maximum=2 * DAY)
            for stage in ("deep", "light", "rem", "awake")
        )
        scores = row.get("sleepScores")
        score = number(scores.get("overallScore"), maximum=100) if isinstance(scores, dict) else None
        naps = row.get("napList")
        nap_seconds = None
        if isinstance(naps, list):
            durations = []
            for nap in naps:
                if not isinstance(nap, dict):
                    continue
                sec = number(nap.get("napTimeSec"), maximum=DAY)
                if sec is None:
                    nap_start = stamp(nap.get("napStartTimestampGMT"))
                    nap_end = stamp(nap.get("napEndTimestampGMT"))
                    if nap_start is not None and nap_end is not None:
                        sec = number(nap_end - nap_start, maximum=DAY)
                if sec is not None:
                    durations.append(sec)
            if durations or not naps:
                nap_seconds = sum(durations)
        observations = sum(value is not None for value in (*stages, score, start, end, nap_seconds))
        if observations:
            confirmed = row.get("sleepWindowConfirmationType") in ("MANUALLY_CONFIRMED", "ENHANCED_CONFIRMED_FINAL")
            keep(self.sleep, day, (confirmed, observations, end or 0),
                 Sleep(start, end, *offsets, stages, score, None if nap_seconds is None else nap_seconds / 3600),
                 report)

    def add_vo2(self, day, row, report):
        estimate = number(row.get("vo2MaxValue"), 1, 150)
        if estimate is None:
            return
        sport = label(row.get("sport"))
        subsport = label(row.get("subSport"), "Generic")
        device = row.get("deviceId")
        code = None
        if isinstance(device, (int, str)) and str(device).isdigit():
            code = self.device_codes.setdefault(str(device), f"Device {len(self.device_codes) + 1}")
        keep(self.vo2, (day, sport, subsport), (stamp(row.get("updateTimestamp")) or 0, code is not None),
             (estimate, code), report)

    def add_activity(self, row):
        start = stamp(row.get("startTimeGmt")) or stamp(row.get("beginTimestamp"))
        elapsed_ms = number(row.get("elapsedDuration"), 1, 7 * DAY * 1000)
        if elapsed_ms is None:
            elapsed_ms = number(row.get("duration"), 1, 7 * DAY * 1000)
        if start is not None and elapsed_ms is not None:
            end = start + max(1, math.ceil(elapsed_ms / 1000))
            sport = label(row.get("activityType"), label(row.get("sportType")))
            offset = offset_pair(start, stamp(row.get("startTimeLocal")))
            self.activities.append(Activity(start, end, sport, bpm(row.get("avgHr")),
                                            bpm(row.get("maxHr")), "Garmin activity summary", offset))

    def add_auto(self, row):
        if row.get("status") not in ("MANUALLY_ACCEPTED", "SYSTEM_ACCEPTED", "ACCEPTED"):
            return
        start = stamp(row.get("acceptedActivityStartTime"))
        end = stamp(row.get("acceptedActivityEndTime"))
        original_start = stamp(row.get("startTimeGMT"))
        offset = offset_pair(original_start, stamp(row.get("startTimeLocal")))
        if start is not None and end is not None and start < end <= start + DAY:
            self.autos.append(Activity(start, end, "Auto-detected", None, None, "Accepted auto-detection", offset))


def keep(mapping, key, rank, value, report):
    if key in mapping:
        report.counts["duplicate_json_records"] += 1
    if key not in mapping or rank > mapping[key][0]:
        mapping[key] = rank, value


class DeviceClock:
    """Apply explicit IANA rules or reliable device wall-time evidence."""

    def __init__(self, zone, windows):
        self.zone = zone
        # Sweep window edges so contradictory offsets stay unknown, including overlaps.
        events = {}
        for start, end, offset in windows:
            events.setdefault(start, []).append((offset, 1))
            events.setdefault(end, []).append((offset, -1))
        self.edges = sorted(events)
        self.offsets = []
        active = {}
        for edge in self.edges:
            for offset, delta in events[edge]:
                active[offset] = active.get(offset, 0) + delta
                if not active[offset]:
                    del active[offset]
            self.offsets.append(next(iter(active)) if len(active) == 1 else None)

    def local(self, second, recorded=None):
        utc = datetime.fromtimestamp(second, UTC)
        if self.zone is not None:
            local = utc.astimezone(self.zone)
            return local, "IANA timezone"
        index = bisect_right(self.edges, second) - 1
        if recorded is None and index >= 0:
            recorded = self.offsets[index]
        if recorded is None:
            return utc, "UTC fallback"
        return utc.astimezone(timezone(timedelta(seconds=recorded))), "Device offset"
