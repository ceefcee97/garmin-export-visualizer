"""Generate a shareable Garmin-shaped ZIP containing invented readings."""

from datetime import datetime, timezone
from io import BytesIO
import json
from pathlib import Path
import struct
import sys
import zipfile

from fitdecode.utils import compute_crc

FIT_EPOCH = 631065600
DATE = "2026-01-10"
START = int(datetime(2026, 1, 10, 14, tzinfo=timezone.utc).timestamp())
U8 = (1, 0x02)
U16 = (2, 0x84)
U32 = (4, 0x86)


def definition(local, message, *fields):
    body = b"".join(bytes((num, *kind)) for num, kind in fields)
    return struct.pack("<BBBH B", 64 | local, 0, 0, message, len(fields)) + body


def data(local, fmt, *values):
    return bytes((local,)) + struct.pack("<" + fmt, *values)


def fit_file(body):
    header = struct.pack("<BBHI4s", 12, 16, 2100, len(body), b".FIT")
    packet = header + body
    return packet + struct.pack("<H", compute_crc(packet))


def monitoring(start=START, anchor=True, closing=True, offset=-21600, readings=85):
    fit_start = start - FIT_EPOCH
    body = definition(0, 0, (0, U8)) + data(0, "B", 32)
    body += definition(1, 103, (253, U32), (0, U32))
    body += definition(2, 55, (26, U16), (27, U8))
    body += definition(3, 55, (253, U32))
    if anchor:
        body += data(1, "II", fit_start, fit_start + offset)
    for i in range(readings):
        body += data(2, "HB", (fit_start + i * 60) % 65536, 65 + i % 6)
    if closing:
        body += data(3, "I", fit_start + (readings - 1) * 60)
    return fit_file(body)


def activity(start=START + 2400):
    fit_start = start - FIT_EPOCH
    body = definition(0, 0, (0, U8)) + data(0, "B", 4)
    body += definition(1, 20, (3, U8))
    body += data(0x80 | (1 << 5) | 29, "B", 180)  # Compressed header before any full timestamp.
    body += definition(2, 20, (253, U32), (3, U8))
    body += data(2, "IB", fit_start, 121)
    body += data(0x80 | (1 << 5) | ((fit_start + 5) % 32), "B", 123)
    for i in range(10, 181, 5):
        body += data(2, "IB", fit_start + i, 120 + i % 15)
    body += definition(3, 18, (2, U32), (5, U8), (7, U32), (16, U8), (17, U8), (253, U32))
    body += data(3, "IBIBBI", fit_start, 1, 180000, 126, 135, fit_start + 180)
    body += definition(4, 34, (253, U32), (5, U32))
    body += data(4, "II", fit_start + 180, fit_start + 180 - 21600)
    return fit_file(body)


def archive_bytes(files):
    stream = BytesIO()
    with zipfile.ZipFile(stream, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in files.items():
            archive.writestr(name, content)
    return stream.getvalue()


def sample(path):
    daily = [
        {"calendarDate": DATE, "totalSteps": 8400, "dailyStepGoal": 8000, "restingHeartRate": 53,
         "version": 2, "wellnessStartTimeGmt": f"{DATE}T06:00:00", "wellnessEndTimeGmt": "2026-01-11T06:00:00",
         "wellnessStartTimeLocal": f"{DATE}T00:00:00", "wellnessEndTimeLocal": "2026-01-11T00:00:00"},
        {"calendarDate": DATE, "totalSteps": 8300, "currentDayRestingHeartRate": 58, "version": 1},
        {"calendarDate": "2026-01-12", "totalSteps": 0, "currentDayRestingHeartRate": 55},
    ]
    sleep = [{"calendarDate": DATE,
              "sleepStartTimestampGMT": f"{DATE}T04:30:00", "sleepEndTimestampGMT": f"{DATE}T12:30:00",
              "sleepStartTimestampLocal": "2026-01-09T22:30:00", "sleepEndTimestampLocal": f"{DATE}T06:30:00",
              "deepSleepSeconds": 3600, "lightSleepSeconds": 15000, "remSleepSeconds": 6000,
              "awakeSleepSeconds": 900, "sleepScores": {"overallScore": 84}, "napList": [{"napTimeSec": 1200}]}]
    vo2 = [{"calendarDate": DATE, "sport": "RUNNING", "vo2MaxValue": 46, "deviceId": 12345678901},
           {"calendarDate": DATE, "sport": "CYCLING", "vo2MaxValue": 50, "deviceId": 12345678901},
           {"calendarDate": "2026-01-12", "sport": "RUNNING", "vo2MaxValue": 47}]
    path.write_bytes(archive_bytes({
        "DI_CONNECT/DI-Connect-Uploaded-Files/UploadedFiles_A.zip": archive_bytes({
            "monitor.bin": monitoring(), "workout.fit": activity(), "broken.fit": b"bad FIT",
            "duplicate.fit": monitoring(), "separate-overlap.fit": monitoring(readings=30),
            "irrelevant.txt": "sample@example.invalid",
        }),
        "DI_CONNECT/DI-Connect-Aggregator/UDSFile_1.json": json.dumps(daily),
        "DI_CONNECT/DI-Connect-Wellness/synthetic_sleepData.json": json.dumps(sleep),
        "DI_CONNECT/DI-Connect-Metrics/MetricsMaxMetData_1.json": json.dumps(vo2),
    }))


if __name__ == "__main__":
    sample(Path(sys.argv[1] if len(sys.argv) > 1 else "synthetic_garmin.zip"))
