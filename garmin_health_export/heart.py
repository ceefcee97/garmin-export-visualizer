"""Store, de-duplicate and aggregate time series with bounded memory."""

from bisect import bisect_right
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime, time, timedelta
import sqlite3

from .metrics import DAY

RULES = {"Workout": (15, 120), "Non-workout": (180, 1800)}
DETAIL_LIMIT = 200_000


@dataclass
class Coverage:
    samples: int = 0
    seconds: int = 0
    bpm_seconds: float = 0.0

    def mean(self, minimum):
        return self.bpm_seconds / self.seconds if self.seconds >= minimum else None


def matches(left, right):
    span = min(left.end, right.end) - max(left.start, right.start)
    return abs(left.start - right.start) <= 90 and span >= 0.8 * max(
        left.end - left.start, right.end - right.start
    )


def accepted_in(session, accepted):
    span = min(session.end, accepted.end) - max(session.start, accepted.start)
    return span >= 0.8 * (accepted.end - accepted.start) and session.start <= accepted.start + 90


@dataclass
class Workout:
    activity: object
    reference: str
    coverage: Coverage


class WorkoutIndex:
    def __init__(self, metrics, fit_groups, report):
        activities = []
        self.allowed = {}
        summary_keys = set()
        for activity in sorted(metrics.activities, key=lambda a: (a.start, a.end, a.sport, -(a.average or 0))):
            key = activity.start, activity.end, activity.sport
            if key in summary_keys:
                report.counts["duplicate_activities"] += 1
                continue
            summary_keys.add(key)
            activities.append(activity)
        for group_id, group in sorted(fit_groups.items(), key=lambda item: item[1].auto):
            for session in group.sessions:
                if group.auto:
                    approvals = [a for a in metrics.autos if accepted_in(session, a)]
                    if approvals:
                        activity = max(approvals, key=lambda a: min(session.end, a.end) - max(session.start, a.start))
                    else:
                        # Some exports provide a saved activity summary but omit the
                        # auto-detection status file. Require a matching saved interval.
                        activity = next((a for a in metrics.activities if matches(a, session)), None)
                        if activity is None:
                            report.counts["unapproved_auto_sessions"] += 1
                            continue
                else:
                    activity = session
                candidates = [
                    (index, a) for index, a in enumerate(activities)
                    if matches(a, activity) or group.auto and matches(a, session)
                ]
                if candidates:
                    index, _ = min(candidates, key=lambda pair: abs(pair[1].start - activity.start) +
                                   abs(pair[1].end - activity.end))
                    report.counts["matched_fit_sessions"] += 1
                else:
                    index = len(activities)
                    activities.append(activity)
                canonical = activities[index]
                start = max(session.start, activity.start, canonical.start)
                end = min(session.end, activity.end, canonical.end)
                if end >= start:
                    self.allowed.setdefault(group_id, []).append((start, end, index, session.offset))
        order = sorted(range(len(activities)), key=lambda index: (activities[index].start, activities[index].end))
        self.rows = [Workout(a, "", Coverage()) for a in activities]
        for ordinal, index in enumerate(order, 1):
            self.rows[index].reference = f"Workout {ordinal:04d}"
        self.ordered = [self.rows[index] for index in order]
        union = []
        for workout in self.ordered:
            activity = workout.activity
            if union and activity.start <= union[-1][1]:
                union[-1] = (union[-1][0], max(union[-1][1], activity.end))
            else:
                union.append((activity.start, activity.end))
        self.starts = [start for start, _ in union]
        self.ends = [end for _, end in union]

    def intersects(self, start, end):
        index = bisect_right(self.starts, end) - 1
        return index >= 0 and self.ends[index] >= start

    def identify(self, group, second):
        for start, end, index, offset in self.allowed.get(group, ()):
            if start <= second <= end:
                return index, offset
        return None, None


class HeartStore:
    def __init__(self, db_path, report):
        self.report = report
        self.db = sqlite3.connect(db_path)
        self.fit_groups = {}
        self.fit_resting = {}
        self.days = defaultdict(lambda: defaultdict(Coverage))
        self.bounds = {}
        self.db.executescript("""
            PRAGMA journal_mode = MEMORY;
            CREATE TABLE monitor (t INTEGER PRIMARY KEY, bpm INTEGER, utc_offset INTEGER, priority INTEGER);
            CREATE TABLE workout (t INTEGER, block INTEGER, bpm INTEGER, PRIMARY KEY(t, block)) WITHOUT ROWID;
            CREATE TABLE selected (
                t INTEGER, category TEXT, bpm INTEGER, utc_offset INTEGER, activity INTEGER,
                PRIMARY KEY(t, category)
            ) WITHOUT ROWID;
        """)

    def close(self):
        self.db.close()

    def add(self, block):
        if block.kind == "activity":
            if block.sessions or block.workouts:
                index = len(self.fit_groups)
                self.fit_groups[index] = block.activity()
                self.db.executemany("INSERT OR IGNORE INTO workout VALUES (?, ?, ?)",
                                    ((second, index, hr) for second, hr in block.workouts))
                self.report.counts["activity_values"] += len(block.workouts)
        else:
            monitor = block.monitor
            self.db.executemany("""
                INSERT INTO monitor VALUES (?, ?, ?, ?)
                ON CONFLICT(t) DO UPDATE SET bpm=excluded.bpm, utc_offset=excluded.utc_offset,
                    priority=excluded.priority WHERE excluded.priority > monitor.priority
            """, ((second, hr, offset, 2 * full + (offset is not None))
                  for second, hr, offset, full in monitor.accepted))
            self.report.counts["monitor_values"] += len(monitor.accepted)
            for second, hr, offset in monitor.resting:
                day = (second + (offset or 0)) // DAY
                if day not in self.fit_resting or self.fit_resting[day][0] < second:
                    self.fit_resting[day] = second, hr, offset

    def summarize(self, metrics, clock):
        index = WorkoutIndex(metrics, self.fit_groups, self.report)
        self.index = index
        for second, hr, offset in self.fit_resting.values():
            local, basis = clock.local(second, offset)
            daily = metrics.resting.get(local.date())
            if daily and daily[1][1] == "Finalized" and basis != "UTC fallback":
                self.report.counts["resting_fit_compared"] += 1
                self.report.counts["resting_fit_agreed"] += hr == daily[1][0]
        for category, chosen in (("Workout", self.choose_workout()), ("Non-workout", self.choose_monitor())):
            pending = []
            previous = None
            for second, hr, offset, workout in chosen:
                local, basis = clock.local(second, offset)
                coverage = self.days[local.date()][category]
                coverage.samples += 1
                self.report.counts[f"{category}_selected"] += 1
                self.report.counts["hr_utc_fallback"] += basis == "UTC fallback"
                if workout is not None:
                    index.rows[workout].coverage.samples += 1
                if previous is not None:
                    self.add_coverage(category, previous, (second, hr, local, basis, workout), clock)
                previous = (second, hr, local, basis, workout)
                if category not in self.bounds:
                    self.bounds[category] = [second, second]
                self.bounds[category][1] = second
                pending.append((second, category, hr, offset, workout))
                if len(pending) >= 8192:
                    self.db.executemany("INSERT INTO selected VALUES (?, ?, ?, ?, ?)", pending)
                    pending.clear()
            self.db.executemany("INSERT INTO selected VALUES (?, ?, ?, ?, ?)", pending)
        self.db.commit()

    def choose_workout(self):
        previous_second = None
        distinct_rows = self.db.execute("SELECT COUNT(*) FROM workout").fetchone()[0]
        self.report.counts["activity_timestamp_duplicates"] += self.report.counts["activity_values"] - distinct_rows
        for second, block, hr in self.db.execute("SELECT t, block, bpm FROM workout ORDER BY t, block"):
            workout, offset = self.index.identify(block, second)
            if workout is None:
                self.report.counts["activity_outside_valid_workouts"] += 1
            elif second == previous_second:
                self.report.counts["activity_timestamp_duplicates"] += 1
            else:
                previous_second = second
                canonical = self.index.rows[workout].activity
                yield second, hr, offset if offset is not None else canonical.offset, workout

    def choose_monitor(self):
        unique = self.db.execute("SELECT COUNT(*) FROM monitor").fetchone()[0]
        self.report.counts["monitor_timestamp_duplicates"] = self.report.counts["monitor_values"] - unique
        for second, hr, offset in self.db.execute("SELECT t, bpm, utc_offset FROM monitor ORDER BY t"):
            if self.index.intersects(second, second):
                self.report.counts["monitor_in_workout"] += 1
            else:
                yield second, hr, offset, None

    def add_coverage(self, category, previous, current, clock):
        start, first_hr, first_local, first_basis, first_workout = previous
        end, last_hr, last_local, last_basis, last_workout = current
        delta = end - start
        gap, _ = RULES[category]
        if not 0 < delta <= gap or first_workout != last_workout:
            return
        if first_workout is None:
            self.report.counts[f"monitor_gap_{delta}"] += 1
            if self.index.intersects(start, end):
                return
        else:
            self.report.counts[f"workout_gap_{delta}"] += 1
            coverage = self.index.rows[first_workout].coverage
            coverage.seconds += delta
            coverage.bpm_seconds += delta * (first_hr + last_hr) / 2
        if not clock.zone and (
            first_basis != last_basis or first_local.utcoffset() != last_local.utcoffset()
        ):
            self.report.counts["hr_clock_transition_segments"] += 1
            return
        start_day, end_day = first_local.date(), last_local.date()
        if start_day == end_day:
            coverage = self.days[start_day][category]
            coverage.seconds += delta
            coverage.bpm_seconds += delta * (first_hr + last_hr) / 2
            return
        midnight = datetime.combine(start_day + timedelta(days=1), time(), tzinfo=first_local.tzinfo)
        split = int(midnight.timestamp())
        if start <= split <= end:
            midpoint = first_hr + (last_hr - first_hr) * (split - start) / delta
            for day, seconds, hr in ((start_day, split - start, (first_hr + midpoint) / 2),
                                      (end_day, end - split, (midpoint + last_hr) / 2)):
                coverage = self.days[day][category]
                coverage.seconds += seconds
                coverage.bpm_seconds += seconds * hr

    def detail(self, days):
        if not days or not self.bounds:
            return 0, None, ()
        latest = max(bounds[1] for bounds in self.bounds.values())
        cutoff = max(0, latest - days * DAY + 1)
        count = self.db.execute("SELECT COUNT(*) FROM selected WHERE t >= ?", (cutoff,)).fetchone()[0]
        rows = self.db.execute("SELECT * FROM selected WHERE t >= ? ORDER BY t, category", (cutoff,))
        return count, cutoff, rows if count <= DETAIL_LIMIT else (),

    def cadence(self, category):
        prefix = "workout_gap_" if category == "Workout" else "monitor_gap_"
        return Counter({int(k.removeprefix(prefix)): v for k, v in self.report.counts.items() if k.startswith(prefix)})
