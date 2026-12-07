"""Create and validate one Excel workbook with native charts."""

from datetime import datetime, time, timedelta
from uuid import uuid4
import xml.etree.ElementTree as ET
import zipfile

import xlsxwriter
from xlsxwriter.exceptions import XlsxWriterException

from . import PROJECT_NAME
from .heart import DETAIL_LIMIT, RULES
from .metrics import UTC

SHEETS = ("Overview", "Heart Rate", "Resting HR", "Sleep", "Steps", "VO2 Max")
HEADER = 5
COLORS = ("#176F8A", "#BA5528", "#6B57A5", "#76A991", "#9D5684")
NAVY = "#153149"
INK = "#233C50"
MUTED = "#51687A"
BORDER = "#DCE5EB"


def daterange(days):
    if days:
        first, last = min(days), max(days)
        span = (last - first).days + 1
        if span + HEADER >= 1048576:
            raise ValueError("Daily history exceeds the Excel row limit")
        for delta in range(span):
            yield first + timedelta(days=delta)


def range_text(days):
    if not days:
        return "—"
    first, last = min(days), max(days)
    return str(first) if first == last else f"{first} to {last}"


class Layout:
    def __init__(self, wb):
        self.wb = wb
        self.formats = {
            "title": wb.add_format({"bold": True, "font_color": NAVY, "font_size": 23}),
            "subtitle": wb.add_format({"font_color": MUTED, "font_size": 11, "text_wrap": True,
                                       "valign": "vcenter"}),
            "section": wb.add_format({"bold": True, "font_color": NAVY, "font_size": 12}),
            "header": wb.add_format({"bold": True, "font_color": "white", "bg_color": NAVY,
                                     "text_wrap": True, "valign": "vcenter"}),
            "date": wb.add_format({"num_format": "yyyy-mm-dd"}),
            "time": wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss"}),
            "decimal": wb.add_format({"num_format": "0.0"}),
            "integer": wb.add_format({"num_format": "#,##0"}),
            "wrap": wb.add_format({"text_wrap": True, "valign": "vcenter"}),
            "utc_offset": wb.add_format({"num_format": '+0;-0;0'}),
            "note": wb.add_format({"font_color": MUTED, "text_wrap": True, "valign": "vcenter"}),
        }
        self.chart_count = 0

    def sheet(self, name, subtitle, last_col, tab_color):
        sheet = self.wb.get_worksheet_by_name(name) or self.wb.add_worksheet(name)
        sheet.hide_gridlines(2)
        sheet.set_tab_color(tab_color)
        sheet.set_row(0, 38)
        sheet.set_row(1, 32)
        sheet.set_row(HEADER, 31)
        sheet.merge_range(0, 0, 0, last_col, name, self.formats["title"])
        sheet.merge_range(1, 0, 1, last_col, subtitle, self.formats["subtitle"])
        sheet.freeze_panes(HEADER + 1, 1)
        return sheet

    def table(self, sheet, col, columns, rows, count, header=HEADER):
        if header + count >= 1048576:
            raise ValueError("Table exceeds the Excel row limit")
        specs = []
        for offset, (name, width, style) in enumerate(columns):
            fmt = self.formats[style] if style else None
            sheet.set_column(col + offset, col + offset, width, fmt)
            spec = {"header": name, "header_format": self.formats["header"]}
            if fmt:
                spec["format"] = fmt
            specs.append(spec)
        written = 0
        for written, row in enumerate(rows, 1):
            for offset, value in enumerate(row):
                if value is not None:
                    fmt = specs[offset].get("format")
                    sheet.write(header + written, col + offset, value, fmt)
        if written != count:
            raise ValueError("Table row count changed while writing")
        if count:
            if sheet.add_table(header, col, header + count, col + len(columns) - 1,
                               {"columns": specs, "style": "Table Style Medium 2"}) != 0:
                raise ValueError("Excel table could not be created")
        else:
            sheet.write_row(header, col, [spec["header"] for spec in specs], self.formats["header"])

    def chart(self, sheet, anchor, title, unit, length, columns, *, category=0, kind="line",
              stacked=False, markers=False, legend=False, hidden=False, y_axis=None):
        if not length or not columns:
            return
        cfg = {"type": kind}
        if stacked:
            cfg["subtype"] = "stacked"
        chart = self.wb.add_chart(cfg)
        name = sheet.name
        for index, (label, column) in enumerate(columns):
            color = COLORS[index % len(COLORS)]
            options = {"name": label, "categories": [name, HEADER + 1, category, HEADER + length, category],
                       "values": [name, HEADER + 1, column, HEADER + length, column]}
            if kind == "column":
                options.update({"fill": {"color": color}, "border": {"none": True}, "gap": 32})
            else:
                options["line"] = {"color": color, "width": 1.45}
                if markers or length == 1:
                    options["marker"] = {"type": "circle", "size": 3 if length > 250 else 4,
                                         "border": {"color": color}, "fill": {"color": color}}
            chart.add_series(options)
        chart.set_size({"width": 630, "height": 300})
        chart.set_title({"name": title, "name_font": {"name": "Aptos", "color": NAVY, "size": 13}})
        axis_font = {"name": "Aptos", "size": 9, "color": MUTED}
        # Select an interval that keeps the date labels readable on short and long histories.
        spacing = max(1, (length + 5) // 6)
        chart.set_x_axis({"date_axis": True, "num_format": "mmm d, yy", "major_unit": spacing,
                          "major_unit_type": "days", "num_font": axis_font, "label_position": "low",
                          "line": {"color": BORDER}})
        axis = {"name": unit, "num_font": axis_font, "name_font": axis_font,
                "major_gridlines": {"visible": True, "line": {"color": BORDER}}}
        if y_axis:
            axis.update(y_axis)
        chart.set_y_axis(axis)
        chart.set_legend({"position": "bottom", "font": axis_font} if legend else {"none": True})
        chart.set_chartarea({"border": {"color": BORDER}, "fill": {"color": "#FFFFFF"}})
        chart.show_blanks_as("gap")
        if hidden:
            chart.show_hidden_data()
        sheet.insert_chart(anchor, chart, {"x_offset": 8, "y_offset": 2, "object_position": 1})
        self.chart_count += 1

    def note(self, sheet, row, first, last, content, height=28):
        sheet.set_row(row, height)
        sheet.merge_range(row, first, row, last, content, self.formats["note"])


def start_link(sheet, cell, target, text):
    sheet.write_url(cell, f"internal:'{target}'!A1", string=text)


def overview(layout, metrics, clock, store, report, detail):
    c = report.counts
    asleep = {day for day, (_, record) in metrics.sleep.items() if record}
    workout_days = {day for day, categories in store.days.items() if
                    categories["Workout"].mean(RULES["Workout"][1]) is not None}
    monitor_days = {day for day, categories in store.days.items() if
                    categories["Non-workout"].mean(RULES["Non-workout"][1]) is not None}
    categories = {
        "Workout": {day for day, data in store.days.items() if data["Workout"].samples},
        "Non-workout": {day for day, data in store.days.items() if data["Non-workout"].samples},
    }
    sources = [
        ("Workout HR", "Heart Rate", categories["Workout"], c["Workout_selected"], "FIT activity records",
         f"{len(workout_days):,} days meet the coverage rule." if workout_days else
         "No days meet the workout coverage rule. See the activity summaries when available."),
        ("Non-workout HR", "Heart Rate", categories["Non-workout"], c["Non-workout_selected"], "FIT monitoring records",
         f"{len(monitor_days):,} days meet the coverage rule." if monitor_days else
         "No days meet the non-workout coverage rule."),
        ("Resting HR", "Resting HR", set(metrics.resting), None, "Garmin daily summary JSON",
         "Finalized value preferred. Current-day fallback is labeled."),
        ("Sleep", "Sleep", asleep, None, "Garmin wellness sleep JSON",
         "Missing stages and scores are blank. Time-of-day trends use local timestamps when available."),
        ("Steps", "Steps", set(metrics.steps), None, "Garmin daily summary JSON",
         "Step goals are shown for days with an exported goal and step total."),
        ("VO2 Max", "VO2 Max", {key[0] for key in metrics.vo2}, len(metrics.vo2), "Garmin MaxMet metrics JSON",
         "Estimates grouped by sport and sub-sport."),
    ]
    subtitle = ("Time basis for FIT and sleep timestamps  •  " +
                (clock.zone.key if clock.zone else "Recorded device offsets when available, with UTC fallback"))
    sheet = layout.sheet("Overview", subtitle, 5, COLORS[0])
    columns = [("Metric", 21, None), ("Date range", 29, None), ("Days", 10, "integer"),
               ("Samples / estimates", 17, "integer"), ("Source", 30, "wrap"), ("Coverage and notes", 61, "wrap")]
    rows = [(metric, range_text(days), len(days), samples, source, note if days else f"No data. {note}")
            for metric, _, days, samples, source, note in sources]
    layout.table(sheet, 0, columns, rows, len(rows))
    for index, (metric, name, *_rest) in enumerate(sources, HEADER + 1):
        sheet.set_row(index, 29)
        start_link(sheet, f"A{index + 1}", name, metric)
    sheet.write("A15", "Export checks", layout.formats["section"])
    entries = [
        f"{c['archives']:,} ZIPs opened, {c['fit_inspected']:,} FITs inspected, {c['fit_supported']:,} supported, "
        f"{c['fit_with_hr']:,} with usable HR. FIT types: " +
        ", ".join(f"{kind} ({n:,})" for kind, n in report.types.most_common()),
        f"JSON chunks read: {c['daily_chunks']} daily, {c['sleep_chunks']} sleep, "
        f"{c['vo2_chunks']} VO2 max, {c['activities_chunks']} activity summaries, {c['auto_chunks']} auto-detection.",
        f"{c['short_accepted']:,} monitoring HR fragments validated, {c['short_omitted']:,} omitted. "
        f"{c['short_wraps']:,} rollovers detected in record order. "
        f"{c['activity_no_time']:,} activity HR readings had no valid timestamp.",
        f"Duplicates removed: {c['duplicate_fit_files']:,} identical FIT files, "
        f"{c['monitor_timestamp_duplicates']:,} monitoring samples, {c['activity_timestamp_duplicates']:,} workout samples, "
        f"{c['duplicate_json_records']:,} competing JSON values.",
        f"{c['monitor_in_workout']:,} monitoring readings fell inside workout intervals. "
        f"{c['activity_outside_valid_workouts']:,} activity readings lacked a matching validated interval.",
        f"FIT resting HR matched finalized daily JSON on {c['resting_fit_agreed']:,} of "
        f"{c['resting_fit_compared']:,} comparable days. The Resting HR sheet uses daily JSON.",
        detail,
        "Calendar dates supplied by Garmin for daily summaries, sleep and VO2 max are preserved. "
        "Blank cells mark gaps. Workout IDs and device labels are local to this workbook.",
    ]
    if report.notices:
        entries += report.notices
    if report.examples:
        entries.append("Skipped items: " + ", ".join(report.examples[:4]) +
                       ". The terminal shows more item locators when available.")
    for row, entry in enumerate(entries, 15):
        layout.note(sheet, row, 0, 5, entry, 35 if len(entry) > 180 else 25)


def heart_rate(layout, store, clock, detail_count, detail_cutoff, detail):
    c = store.report.counts
    sheet = layout.sheet("Heart Rate",
                         "Time-weighted daily bpm from FIT activity and monitoring records. "
                         "Each plot shows only days that meet its observed-minutes threshold.", 7, COLORS[1])
    layout.note(sheet, 3, 0, 6, "Workout  •  15 s maximum gap, 2 min minimum.  "
                "Non-workout  •  3 min maximum gap, 30 min minimum. Blank means missing or below threshold.")
    sheet.merge_range("H4:L4", "")
    sheet.merge_range("M4:S4", "")
    sheet.write_url("H4", "internal:'Heart Rate'!T6", string="Activity summaries")
    sheet.write_url("M4", "internal:'Heart Rate'!AD6", string="Recent FIT detail")
    sheet.set_column("H:S", 9)
    days = list(daterange(store.days))
    columns = [("Date", 15, "date"), ("Workout mean (bpm)", 18, "decimal"),
               ("Workout observed (min)", 18, "decimal"), ("Workout samples", 14, "integer"),
               ("Non-workout mean (bpm)", 20, "decimal"),
               ("Non-workout observed (min)", 20, "decimal"), ("Non-workout samples", 16, "integer")]

    def daily():
        for day in days:
            row = [day]
            for category in RULES:
                observed = store.days.get(day, {}).get(category)
                if observed and (observed.samples or observed.seconds):
                    row.extend((observed.mean(RULES[category][1]), observed.seconds / 60, observed.samples))
                else:
                    row.extend((None, None, None))
            yield row

    layout.table(sheet, 0, columns, daily(), len(days))
    for category, column, anchor in (("Workout", 1, "I6"), ("Non-workout", 4, "I23")):
        if any(values[category].mean(RULES[category][1]) is not None for values in store.days.values()):
            layout.chart(sheet, anchor, f"{category} daily mean", "bpm", len(days), [(category, column)], markers=True)
        else:
            sheet.write(anchor, f"No {category.lower()} days meet the coverage rule.", layout.formats["note"])
    if not days:
        layout.note(sheet, HEADER + 1, 0, 6, "No usable timestamped heart-rate samples were selected.")

    activity_col, detail_col = 19, 29
    sheet.write("T3", "Activity summaries", layout.formats["section"])
    sheet.write("AD3", "Recent FIT detail", layout.formats["section"])
    sheet.merge_range("T4:AB4", "Use Sport to filter. FIT mean uses observed time. "
                      "Garmin average and maximum are activity summaries.", layout.formats["note"])
    detail_message = (
        f"{detail_count:,} samples since {datetime.fromtimestamp(detail_cutoff, UTC):%Y-%m-%d %H:%M} UTC."
        if detail_cutoff is not None and detail_count <= DETAIL_LIMIT else
        "Raw detail omitted because the requested window exceeds the workbook row budget."
        if detail_cutoff is not None else "Raw detail disabled or no usable samples."
    )
    sheet.merge_range("AD4:AK4", detail_message, layout.formats["note"])
    sheet.write_url("T5", "internal:'Heart Rate'!A1", string="Back to daily heart rate")
    sheet.write_url("AD5", "internal:'Heart Rate'!A1", string="Back to daily heart rate")

    def activity_rows():
        for workout in store.index.ordered:
            activity = workout.activity
            local, basis = clock.local(activity.start, activity.offset)
            yield (workout.reference, local.date(), activity.sport,
                   workout.coverage.mean(RULES["Workout"][1]), activity.average, activity.maximum,
                   workout.coverage.seconds / 60 if workout.coverage.samples else None,
                   workout.coverage.samples or None, f"{activity.source} • {basis}")

    activities = store.index.ordered
    layout.table(sheet, activity_col, [
        ("Workout ID", 17, None), ("Start date", 15, "date"), ("Sport", 23, None),
        ("FIT mean (bpm)", 16, "decimal"), ("Garmin avg (bpm)", 16, "decimal"),
        ("Garmin max (bpm)", 16, "decimal"), ("Observed (min)", 16, "decimal"),
        ("Sample count", 16, "integer"), ("Source and clock", 38, None),
    ], activity_rows(), len(activities))

    if not c["Workout_selected"] and any(row.activity.average or row.activity.maximum for row in activities):
        layout.chart(sheet, "I6", "Activity summaries • average and maximum", "bpm", len(activities),
                     [("Garmin average", activity_col + 4), ("Garmin maximum", activity_col + 5)],
                     category=activity_col + 1, markers=True, legend=True, kind="scatter")

    def detail_rows():
        for second, category, hr, offset, workout_id in detail:
            local, basis = clock.local(second, offset)
            workout = store.index.rows[workout_id] if workout_id is not None else None
            minutes = round(local.utcoffset().total_seconds() / 60)
            yield (local.replace(tzinfo=None), datetime.fromtimestamp(second, UTC).replace(tzinfo=None),
                   minutes, hr, category, workout.reference if workout else None,
                   workout.activity.sport if workout else None, basis)

    layout.table(sheet, detail_col, [
        ("Display timestamp", 24, "time"), ("UTC timestamp", 24, "time"),
        ("UTC offset (min)", 16, "utc_offset"), ("Heart rate (bpm)", 16, "integer"),
        ("Category", 17, None), ("Workout ID", 18, None), ("Sport", 23, None), ("Time basis", 18, None),
    ], detail_rows(), detail_count if detail_count <= DETAIL_LIMIT else 0)


def resting_hr(layout, metrics):
    values = metrics.resting
    days = list(daterange(values))
    sheet = layout.sheet("Resting HR", "Garmin daily summary JSON • Finalized resting HR takes precedence. "
                         "The current-day field fills days without a finalized value.", 6, COLORS[0])
    layout.table(sheet, 0, [("Date", 16, "date"), ("Resting HR (bpm)", 19, "integer"),
                            ("Quality", 26, None)],
                 ((day, *values.get(day, (None, (None, None)))[1]) for day in days), len(days))
    if days:
        layout.chart(sheet, "E6", "Daily resting heart rate", "bpm", len(days), [("Resting HR", 1)])
    else:
        sheet.write("A7", "No daily resting heart-rate records found.")


def sleep_offset(store, second):
    # Require nearby monitoring observations on both sides with the same offset.
    # A single offset cannot locate a daylight-saving or travel transition.
    query = "SELECT utc_offset FROM monitor WHERE t BETWEEN ? AND ? AND utc_offset IS NOT NULL ORDER BY t "
    before = store.db.execute(query + "DESC LIMIT 1", (second - 900, second)).fetchone()
    after = store.db.execute(query + "ASC LIMIT 1", (second, second + 900)).fetchone()
    return before[0] if before is not None and before == after else None


def sleep(layout, metrics, clock, store, report):
    values = metrics.sleep
    days = list(daterange(values))
    sheet = layout.sheet("Sleep", "Garmin wellness sleep JSON • Sleep hours sum reported deep, light and REM stages. "
                         "Awake time and naps are shown separately.", 10, COLORS[2])
    timing = []
    score_present = False
    stage_present = set()

    def rows():
        nonlocal score_present
        for day in days:
            if day not in values:
                timing.append((None, None))
                yield (day,)
                continue
            record = values[day][1]
            times = []
            for second, offset in ((record.start, record.start_offset), (record.end, record.end_offset)):
                if second is None:
                    times.append((None, None))
                else:
                    if offset is None and clock.zone is None:
                        offset = sleep_offset(store, second)
                    times.append(clock.local(second, offset))
            naive = [local.replace(tzinfo=None) if local else None for local, _ in times]
            bases = {basis for _, basis in times if basis is not None}
            if "UTC fallback" in bases:
                report.counts["sleep_utc_fallback"] += 1
            midnight = datetime.combine(day, time())
            timing.append(tuple((value - midnight).total_seconds() / 3600 if value is not None and
                                basis != "UTC fallback" else None for value, (_, basis) in zip(naive, times)))
            stages = tuple(seconds / 3600 if seconds is not None else None for seconds in record.stages)
            total = sum(value for value in stages[:3] if value is not None) if any(
                value is not None for value in stages[:3]) else None
            stage_present.update(i for i, value in enumerate(stages) if value is not None)
            score_present |= record.score is not None
            yield day, *naive, total, *stages, record.score, record.nap_hours, " / ".join(sorted(bases)) or None

    layout.note(sheet, 3, 0, 10, "The timing plot uses hours from midnight on the wake date. "
                "For example, −1 h is 11 p.m. the previous evening. UTC fallback times appear only in the table.")
    layout.table(sheet, 0, [
        ("Wake date", 14, "date"), ("Sleep start (display)", 23, "time"), ("Sleep end (display)", 23, "time"),
        ("Sleep (h)", 13, "decimal"), ("Deep (h)", 12, "decimal"), ("Light (h)", 12, "decimal"),
        ("REM (h)", 12, "decimal"), ("Awake (h)", 12, "decimal"), ("Score", 11, "integer"),
        ("Naps (h)", 12, "decimal"), ("Time basis", 28, None),
    ], rows(), len(days))
    if not days:
        sheet.write("A7", "No measured sleep records found.")
        return
    for i, name in enumerate(("Start hours from wake-date midnight", "Wake hours from wake-date midnight"), 35):
        sheet.write(HEADER, i, name)
        sheet.set_column(i, i, 15, None, {"hidden": True})
    for row, (start, end) in enumerate(timing, HEADER + 1):
        if start is not None:
            sheet.write_formula(row, 35, f"=24*(B{row + 1}-A{row + 1})", None, start)
        if end is not None:
            sheet.write_formula(row, 36, f"=24*(C{row + 1}-A{row + 1})", None, end)
    stages = [("Deep", 4), ("Light", 5), ("REM", 6), ("Awake", 7)]
    layout.chart(sheet, "M6", "Nightly sleep stages", "Hours", len(days),
                 [series for i, series in enumerate(stages) if i in stage_present],
                 kind="column", stacked=True, legend=True, y_axis={"min": 0})
    if score_present:
        layout.chart(sheet, "M23", "Overall sleep score", "Score", len(days), [("Sleep score", 8)],
                     y_axis={"min": 0, "max": 100})
    if any(start is not None or end is not None for start, end in timing):
        layout.chart(sheet, "M40", "Sleep start and wake time", "Hours from wake-date midnight", len(days),
                     [("Sleep start", 35), ("Wake", 36)], legend=True, hidden=True)
    else:
        sheet.write("M40", "No local sleep times available for the timing plot.")


def steps(layout, metrics):
    values = metrics.steps
    days = list(daterange(values))
    sheet = layout.sheet("Steps", "Garmin daily summary JSON • Exported step totals and daily goals.", 6, COLORS[3])
    layout.table(sheet, 0, [("Date", 16, "date"), ("Steps", 18, "integer"), ("Daily goal", 18, "integer")],
                 ((day, *values.get(day, (None, (None, None)))[1]) for day in days), len(days))
    if days:
        series = [("Steps", 1)]
        if any(goal is not None for _, (_, goal) in values.values()):
            series.append(("Daily goal", 2))
        layout.chart(sheet, "E6", "Daily steps and goal", "Steps", len(days), series,
                     legend=len(series) > 1, y_axis={"min": 0})
    else:
        sheet.write("A7", "No daily step totals found.")


def vo2(layout, metrics):
    values = metrics.vo2
    ordered = sorted(values.items())
    table_rows = {key: index for index, (key, _) in enumerate(ordered, HEADER + 2)}
    sheet = layout.sheet("VO2 Max", "Garmin MaxMet metrics JSON • One estimate per date, sport and sub-sport. "
                         "Markers show the recorded dates.", 6, COLORS[4])
    layout.table(sheet, 0, [
        ("Date", 15, "date"), ("Sport", 18, None), ("Sub-sport", 20, None),
        ("Estimate (mL/kg/min)", 20, "decimal"), ("Device label", 17, None),
    ], ((day, sport, sub, *ranked[1]) for (day, sport, sub), ranked in ordered), len(values))
    if not values:
        sheet.write("A7", "No VO2 max estimates found.")
        return
    days = list(daterange({key[0] for key in values}))
    sports = sorted({(key[1], key[2]) for key in values})
    sheet.set_column(39, 39 + len(sports), 15, None, {"hidden": True})
    sheet.write(HEADER, 39, "Date")
    for row, day in enumerate(days, HEADER + 1):
        sheet.write(row, 39, day, layout.formats["date"])
    series = []
    for column, (sport, sub) in enumerate(sports, 40):
        name = sport if sub == "Generic" else f"{sport} • {sub}"
        series.append((name, column))
        sheet.write(HEADER, column, name)
        for row, day in enumerate(days, HEADER + 1):
            key = day, sport, sub
            if key in values:
                table_row = table_rows[key]
                sheet.write_formula(row, column, f"=D{table_row}", None, values[key][1][0])
    for chart_number, first in enumerate(range(0, len(series), 5)):
        layout.chart(sheet, f"G{6 + 17 * chart_number}", "VO2 max by sport", "mL/kg/min",
                     len(days), series[first:first + 5], category=39, markers=True, legend=True, hidden=True)


def write_workbook(output, scratch, metrics, clock, store, report, detail_days):
    c = report.counts
    detail_count, detail_cutoff, detail = store.detail(detail_days)
    if detail_count > DETAIL_LIMIT:
        report.notices.append(f"The {detail_days}-day request contains {detail_count:,} raw HR rows. "
                              f"Raw detail was omitted because the workbook budget is {DETAIL_LIMIT:,} rows. "
                              "Use a shorter --hr-detail-days window.")
    info = (f"{detail_count:,} samples in the latest {detail_days} × 24 h window."
            if detail_cutoff is not None else "Raw HR detail disabled or no timestamped readings selected.")
    if c["fit_errors"] or c["zip_errors"] or any(k.endswith("_errors") for k in c):
        skipped = sum(count for name, count in c.items() if name.endswith("_errors"))
        report.notices.append(f"Skipped {skipped:,} unreadable, corrupt or oversized input items.")
    if c["short_omitted"]:
        report.notices.append(f"Omitted {c['short_omitted']:,} monitoring HR readings with unvalidated timestamps.")
    if c["hr_utc_fallback"]:
        report.notices.append(f"{c['hr_utc_fallback']:,} HR samples used UTC where the device offset was unknown. "
                              "Use --timezone to apply a consistent display zone.")
    if c["hr_clock_transition_segments"]:
        report.notices.append(f"Left {c['hr_clock_transition_segments']:,} short HR intervals out of daily means "
                              "because the device offset changed or became unknown mid-interval.")
    if not c["Workout_selected"] or not c["Non-workout_selected"]:
        report.notices.append("Missing usable FIT heart rate for at least one category. "
                              "Activity-only averages and maxima appear when Garmin exported them.")
    for name, values in (("resting HR", metrics.resting), ("sleep", metrics.sleep),
                         ("steps", metrics.steps), ("VO2 max", metrics.vo2)):
        if not values:
            report.notices.append(f"No {name} data found.")
    # Stage in the output directory so Windows applies the same access rules
    # as it does to a normally saved file. The scratch directory is private.
    temp = output.with_name(f".garmin-workbook-{uuid4().hex}.xlsx")
    with temp.open("xb"):
        pass
    try:
        with xlsxwriter.Workbook(temp, {"strings_to_formulas": False, "strings_to_urls": False,
                                       "tmpdir": scratch}) as wb:
            wb.set_properties({"title": PROJECT_NAME, "author": PROJECT_NAME})
            layout = Layout(wb)
            # Reserve the first tab so checks can use the final sleep fallback count.
            overview_sheet = wb.add_worksheet("Overview")
            heart_rate(layout, store, clock, detail_count, detail_cutoff, detail)
            resting_hr(layout, metrics)
            sleep(layout, metrics, clock, store, report)
            steps(layout, metrics)
            vo2(layout, metrics)
            if c["sleep_utc_fallback"]:
                report.notices.append(f"{c['sleep_utc_fallback']:,} sleep rows used UTC for at least one endpoint. "
                                      "Those UTC endpoints are omitted from the local time-of-day chart.")
            overview(layout, metrics, clock, store, report, info)
            overview_sheet.activate()
        verify(temp, layout.chart_count)
        temp.replace(output)
    except XlsxWriterException as error:
        raise ValueError(f"Excel workbook could not be written: {error}") from error
    finally:
        temp.unlink(missing_ok=True)


def verify(path, chart_count):
    namespace = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as archive:
        names = archive.namelist()
        if archive.testzip() is not None:
            raise ValueError("Workbook failed ZIP integrity check")
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        tabs = tuple(sheet.attrib["name"] for sheet in workbook.findall("x:sheets/x:sheet", namespace))
        chart_paths = [name for name in names if name.startswith("xl/charts/chart") and name.endswith(".xml")]
        if tabs != SHEETS or len(chart_paths) != chart_count:
            raise ValueError("Workbook sheets or charts did not match the requested layout")
        for chart in chart_paths:
            ET.fromstring(archive.read(chart))
