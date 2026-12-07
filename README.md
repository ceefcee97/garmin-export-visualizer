# garmin-export-visualizer

`garmin-export-visualizer` analyzes Garmin Connect data exports locally and creates an Excel workbook with editable charts for workout and non-workout heart rate, resting heart rate, sleep, steps, and VO2 max.

**`garmin-export-visualizer` is an independent project. Garmin has neither reviewed nor endorsed the code, and the project has no affiliation with Garmin.**

Request and download your data from Garmin Connect first. Then point the program at the original export ZIP or the top-level extracted folder containing DI_CONNECT. The program discovers loose FIT files and ZIP parts automatically and processes them offline.

## Dependencies

The importer requires Python 3.11 or newer and supports these package versions.

~~~text
fitdecode>=0.11,<0.12
XlsxWriter>=3.3,<3.4
tzdata>=2025.2,<2027
~~~

The setup commands install the exact versions tested for this project, listed in `constraints.txt`.

## Run on Windows

From PowerShell, in the project folder, substitute the path to your Garmin export and use the local virtual environment.

~~~powershell
.\.venv\Scripts\python.exe -m garmin_health_export --input "C:\path\to\Garmin-export.zip" --output ".\garmin_health.xlsx"
~~~

To set up a fresh copy with Python 3.11 or newer, run these once from the project folder.

~~~powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r constraints.txt
~~~

## Run on macOS or Linux

~~~bash
python3 -m venv .venv
.venv/bin/python -m pip install -r constraints.txt
.venv/bin/python -m garmin_health_export --input "/path/to/Garmin-export" --output "./garmin_health.xlsx"
~~~

Open the resulting workbook in Excel. The **Overview** tab links to each metric and reports detected data, coverage and warnings. On **Heart Rate**, use **Activity summaries** and **Recent FIT detail** to jump to the filterable tables. Close an existing output workbook before rerunning so the program can replace it.

## Options

| Option | Behavior |
| --- | --- |
| --input | Required. Give the full path to the Garmin ZIP or extracted export folder. |
| --output | Defaults to garmin_health.xlsx in the working directory. |
| --timezone | Optional IANA time zone, such as America/Chicago. Applies a consistent time zone to timestamped data, including daylight-saving rules. |
| --hr-detail-days | Defaults to 30. Includes that many 24-hour periods ending at the newest usable heart-rate reading. Use 0 for daily summaries and activity summaries only. The workbook reports if the requested detail exceeds 200,000 rows and omits that detail table’s rows. Shorten the window to include them. Daily charts use the full history. |
| --help | Lists command-line options. |

## How to read the workbook

- **Workout heart rate.** A recorded session or saved Garmin activity defines a workout interval. Activity FIT samples must be inside a validated interval. Auto-detected FITs require a matching accepted detection or saved activity, and are clipped to the validated interval. Saved summaries and uploaded records take precedence over matching auto-detections. At an overlapping second, the first eligible uploaded record wins. Activity-level Garmin averages and maxima appear in their own columns, including as a chart when no workout FIT samples are usable.
- **Non-workout heart rate.** Uses validated monitoring readings outside all workouts. The decoder reconstructs each 16-bit time fragment from full FIT timestamps in the same file, checks rollovers, and checks each reconstructed run against a later full timestamp or terminal time evidence. An unconfirmed run stays out of the workbook. Coincident monitoring readings prefer a full timestamp and then a recorded UTC offset, with ties resolved by input order. [Garmin FIT timestamp field discussion](https://forums.garmin.com/developer/fit-sdk/f/discussion/424427/convert-timestamp-16-to-date) · [Garmin FIT date and time reference](https://developer.garmin.com/fit/articles/cookbook/datetime.html)
- **Daily heart-rate averages.** Uses linear time-weighting between consecutive observations up to 15 seconds apart for workouts and 180 seconds for non-workouts. The export typically records HR every second during workouts and once per minute otherwise. Coverage of 2 minutes for workouts and 30 minutes for non-workouts is required for a displayed mean. The workbook reports sample counts and integrated minutes. Integration splits at local midnight, and stops when a gap spans a workout or the readings belong to different workouts. It omits short intervals where the device offset becomes uncertain. Missing days and under-covered means appear as blanks.
- **Time zones.** Internal timestamps are UTC. By default, the workbook uses recorded FIT offsets and reliable Garmin daily-summary offset windows. Explicit sleep wall times take precedence for sleep. When a sleep endpoint has no explicit offset, matching monitoring offsets on both sides within 15 minutes provide device evidence. If the device offset is unknown, the workbook labels the display as UTC fallback and leaves that endpoint out of the local sleep timing chart. Travel can change the displayed offset. Repeated local times can be distinguished using the UTC timestamp and offset in the heart-rate detail. Garmin’s daily calendar dates are preserved, including wake dates, even when you set a different display zone.
- **Resting heart rate and steps.** Daily JSON supplies both. A finalized resting rate takes precedence, and a current-day value is labeled when used. Duplicate daily measurements prefer newer Garmin versions. The workbook reports how often FIT resting heart rate matched the finalized JSON series. Steps of zero are preserved when present. A missing total or goal stays blank.
- **Sleep.** Duration sums the reported deep, light and REM stage seconds. Awake time and nap hours are separate. The timing chart uses hours from midnight on the wake date. A bedtime plotted at −1 h means 11 p.m. the previous evening.
- **VO2 max.** Estimates come from Garmin MaxMet metrics. Each sport and sub-sport retains its own series and the latest estimate per day. Markers show actual estimate dates, with gaps when Garmin supplied none. Device labels are workbook-local.

The scanner checks FIT CRCs, skips unreadable inputs and reports safe locators by input and ZIP-member ordinal. It uses a temporary local database for timestamped samples and writes the workbook atomically after checking the package. Workbook generation never needs Garmin credentials. Keep the source ZIP, extracted personal files, and resulting workbook private.

## Tests and a shareable example

The tests generate invented sessions, monitoring timestamps, and daily records. The synthetic ZIP includes a corrupt FIT member to show how the program handles an otherwise usable export.

~~~powershell
.\.venv\Scripts\python.exe -m unittest discover -v
.\.venv\Scripts\python.exe -m tests.synthetic synthetic_garmin.zip
.\.venv\Scripts\python.exe -m garmin_health_export --input synthetic_garmin.zip --output synthetic_health.xlsx
~~~

The same commands work with .venv/bin/python on macOS and Linux. The GitHub Actions workflow runs the synthetic suite across Windows, macOS and Linux after it is committed and pushed to a GitHub repository.

## Project identity

Use the `garmin-export-visualizer` name for public listings and repository names, and use original graphics for project branding. Use Garmin Connect to identify the source of compatible exports. [USPTO guidance on trademark confusion](https://www.uspto.gov/trademarks/basics/why-search-similar-trademarks)
