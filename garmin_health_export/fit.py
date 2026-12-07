"""Decode FIT files and validate their monitoring time fragments."""

from collections import Counter
from dataclasses import dataclass, field
import hashlib
import io
import math

import fitdecode

from .metrics import Activity, DAY, FIT_EPOCH, bpm, label, number, wall_offset
from .sources import FIT_LIMIT

MODULUS = 65536
MAX_MONITOR_STEP = 6 * 3600
MIN_FIT_TIME = 0x10000000


def fit_time(value):
    if isinstance(value, int) and MIN_FIT_TIME <= value < 0xFFFFFFFF:
        return FIT_EPOCH + value
    return None


class HashingStream(io.RawIOBase):
    def __init__(self, stream):
        self.stream = stream
        self.digest = hashlib.sha256()

    def readable(self):
        return True

    def readinto(self, buffer):
        count = self.stream.readinto(buffer)
        if count:
            self.digest.update(memoryview(buffer)[:count])
        return count


@dataclass
class MonitorClock:
    """Validate a run of fragments against the next full source timestamp."""

    stats: dict
    first: int | None = None
    previous: int | None = None
    failed: bool = False
    pending: list = field(default_factory=list)
    accepted: list = field(default_factory=list)
    full_evidence: int | None = None
    offset: int | None = None
    resting: list = field(default_factory=list)

    def evidence(self, timestamp):
        if self.full_evidence is None or timestamp > self.full_evidence:
            self.full_evidence = timestamp

    def anchor(self, timestamp):
        self.evidence(timestamp)
        if self.first is None:
            self.first = timestamp
        if self.previous is not None:
            self.flush(timestamp)
        self.previous = timestamp
        self.failed = False

    def flush(self, upper):
        if not self.pending:
            return
        if not self.failed and upper is not None and self.previous <= upper:
            self.accepted.extend(self.pending)
            self.stats["short_accepted"] += len(self.pending)
        else:
            self.stats["short_omitted"] += len(self.pending)
        self.pending.clear()

    def fragment(self, low, heart_rate):
        if self.previous is None or self.failed:
            if heart_rate is not None:
                self.stats["short_omitted"] += 1
            return
        step = (low - (self.previous - FIT_EPOCH)) % MODULUS
        if step > MAX_MONITOR_STEP or self.previous + step > self.first + 2 * DAY:
            self.failed = True
            if heart_rate is not None:
                self.stats["short_omitted"] += 1
            return
        if low < (self.previous - FIT_EPOCH) % MODULUS:
            self.stats["short_wraps"] += 1
        self.previous += step
        if heart_rate is not None:
            self.pending.append((self.previous, heart_rate, self.offset, 0))

    def finish(self):
        self.flush(self.full_evidence)


@dataclass
class FitActivity:
    sessions: list
    auto: bool


@dataclass
class Block:
    stats: dict
    auto: bool
    kind: str | int | None = None
    has_full_timestamp: bool = False
    offset: int | None = None
    workouts: list = field(default_factory=list)
    sessions: list = field(default_factory=list)
    monitor: MonitorClock = field(init=False)

    def __post_init__(self):
        self.monitor = MonitorClock(self.stats)

    def read(self, message):
        name = message.name
        if name == "file_id":
            self.kind = message.get_value("type", fallback=None)
            return
        if not supported(self.kind):
            return
        raw = {value.name: value.raw_value for value in message.fields}
        timestamp = fit_time(raw.get("timestamp"))
        if timestamp is not None and message.time_offset is None:
            self.has_full_timestamp = True
        if not self.has_full_timestamp:
            timestamp = None
        if self.kind == "activity":
            self.read_activity(message, timestamp, raw)
        else:
            self.read_monitor(name, timestamp, raw)

    def read_activity(self, message, timestamp, raw):
        if message.name == "record":
            heart_rate = bpm(raw.get("heart_rate"))
            if heart_rate is not None:
                if timestamp is not None:
                    self.workouts.append((timestamp, heart_rate))
                else:
                    self.stats["activity_no_time"] += 1
        elif message.name == "session":
            start = fit_time(raw.get("start_time"))
            elapsed = number(message.get_value("total_elapsed_time", fallback=None), 0.001, 7 * DAY)
            end = start + math.ceil(elapsed) if start is not None and elapsed is not None else timestamp
            if start is not None and end is not None and start < end <= start + 7 * DAY:
                sport = label(message.get_value("sport", fallback=None))
                self.sessions.append((start, end, sport, bpm(raw.get("avg_heart_rate")), bpm(raw.get("max_heart_rate"))))
        elif message.name == "activity" and timestamp is not None:
            local = fit_time(raw.get("local_timestamp"))
            if local is not None:
                self.offset = wall_offset(local - timestamp)

    def read_monitor(self, name, timestamp, raw):
        monitor = self.monitor
        if timestamp is not None and name in ("monitoring_info", "monitoring", "monitoring_hr_data"):
            monitor.evidence(timestamp)
        if name == "monitoring_info" and timestamp is not None:
            if monitor.previous is None or timestamp >= monitor.previous:
                monitor.anchor(timestamp)
            local = fit_time(raw.get("local_timestamp"))
            if local is not None:
                monitor.offset = wall_offset(local - timestamp)
        if name == "monitoring_hr_data" and timestamp is not None:
            resting = bpm(raw.get("resting_heart_rate"))
            if resting is not None:
                monitor.resting.append((timestamp, resting, monitor.offset))
        if name != "monitoring":
            return
        heart_rate = bpm(raw.get("heart_rate"))
        low = raw.get("timestamp_16")
        if timestamp is not None:
            monitor.anchor(timestamp)
            local = fit_time(raw.get("local_timestamp"))
            if local is not None:
                monitor.offset = wall_offset(local - timestamp)
            if heart_rate is not None:
                monitor.accepted.append((timestamp, heart_rate, monitor.offset, 1))
        elif isinstance(low, int) and 0 <= low < MODULUS:
            monitor.fragment(low, heart_rate)
        elif heart_rate is not None:
            self.stats["short_omitted"] += 1

    def activity(self):
        source = "Auto-detected FIT" if self.auto else "Activity FIT"
        return FitActivity([Activity(*session, source, self.offset) for session in self.sessions], self.auto)


def supported(kind):
    return kind == "activity" or isinstance(kind, str) and kind.startswith("monitoring")


def decode(source, seen, report):
    if source.size > FIT_LIMIT:
        raise ValueError("FIT size limit")
    stats = Counter()
    blocks = []
    with source.open() as stream, io.BufferedReader(HashingStream(stream), 65536) as buffered:
        if buffered.peek(12)[8:12] != b".FIT":
            raise ValueError("FIT signature missing")
        with fitdecode.FitReader(buffered, processor=None, check_crc=fitdecode.CrcCheck.RAISE,
                                 error_handling=fitdecode.ErrorHandling.RAISE) as reader:
            block = None
            for frame in reader:
                if isinstance(frame, fitdecode.FitHeader):
                    block = Block(stats, source.auto)
                elif isinstance(frame, fitdecode.FitDataMessage):
                    block.read(frame)
                elif isinstance(frame, fitdecode.FitCRC):
                    block.monitor.finish()
                    blocks.append(block)
        digest = buffered.raw.digest.digest()
    if digest in seen:
        report.counts["duplicate_fit_files"] += 1
        return []
    seen.add(digest)
    report.counts.update(stats)
    for block in blocks:
        report.types[str(block.kind or "unknown")] += 1
    report.counts["fit_decoded"] += 1
    report.counts["fit_supported"] += any(supported(block.kind) for block in blocks)
    report.counts["fit_with_hr"] += any(block.workouts or block.monitor.accepted for block in blocks)
    return blocks
