# Outlook calendar to Excel

A small production or maintenance team often plans work on a shared Outlook calendar: each appointment carries the date, line or area, job code, quantity, and job type in the subject. Someone then retypes those rows into an Excel planning workbook. When the calendar changes, the workbook stays stale until the next manual pass, and the two copies drift apart.

![Before and after: an Outlook calendar CSV export and the refreshed Excel schedule with its Exceptions sheet](docs/images/before-after.png)

## Quick start on Windows

Python 3.10 or later is required ([python.org](https://www.python.org/downloads/)).

Double-click `run.bat` in the repository folder. It creates a virtual environment in `.venv`, installs the package, and refreshes the schedule for January 2027 from the sample Outlook export files, so no Microsoft account is needed.

When it finishes, open `output\production_schedule.xlsx`.

The rest of this README describes the project in detail, including manual setup for Windows, Linux and macOS.

This project refreshes that workbook from the calendar. The primary route reads a shared or delegated calendar through Microsoft Graph. When API access is not available, the same command reads Outlook's standard CSV or ICS export from a known folder. Subjects that follow the configured convention become columns. Subjects that do not parse stay on the Entries sheet and are also listed on Exceptions, so a bad title is visible instead of disappearing.

## Before and after

| Before | After |
| --- | --- |
| A planner copies each appointment into Excel by hand. | One refresh reads the shared calendar or a dropped export file. |
| A moved job, a cancelled run, or a new maintenance window is easy to miss. | Re-running the command rebuilds the workbook from the current source. |
| A mistyped subject is either skipped or pasted as free text. | The row is kept, marked unparsed, and listed on Exceptions with the reason. |
| Two people can hold different copies of "the" schedule. | Everyone opens the same refreshed `.xlsx`. |

## How it works

```
 Shared Outlook calendar                 Outlook export folder
 (Graph calendarView)                    (CSV or ICS)
            \                               /
             \                             /
              v                           v
           Raw events  -->  subject parser  -->  Entries + Exceptions
                                                    |
                                                    v
                                         production_schedule.xlsx
```

1. **Read.** `--source graph` authenticates with MSAL and calls `calendarView` for the date range. `--source export` reads a `.csv` or `.ics` file.
2. **Parse.** Each subject is split with the configured delimiter and field names. The default convention is `L1 | JOB-104 | 500 | Full run` (`line`, `job_code`, `quantity`, `job_type`).
3. **Flag.** A subject with the wrong number of fields, an empty field, or a non-numeric quantity is not dropped.
4. **Write.** openpyxl writes an Entries table and an Exceptions sheet. A second run replaces the workbook instead of appending rows.

Cancelled Graph events are omitted. Export files have no cancelled flag, so whatever Outlook wrote is what the parser sees.

## Project layout

```
.
├── README.md
├── LICENSE
├── pyproject.toml
├── requirements.txt
├── .env.example
├── src/outlook_schedule/     # library and CLI
│   ├── cli.py                # refresh --source graph|export
│   ├── config.py             # env / .env settings
│   ├── graph.py              # MSAL + calendarView
│   ├── csv_export.py         # Outlook CSV reader
│   ├── ics_export.py         # ICS reader (icalendar)
│   ├── subject.py            # configurable subject convention
│   ├── excel.py              # Entries table + Exceptions sheet
│   └── refresh.py            # pipeline
├── sample_data/
│   ├── generate_exports.py   # writes TEST CSV and ICS exports
│   └── exports/              # generated TEST calendar files
├── scripts/
│   ├── refresh.bat           # double-click export refresh on Windows
│   └── refresh.cmd
├── docs/
│   ├── azure-app-registration.md
│   └── powerquery/
│       ├── README.md
│       └── calendar_export.pq
├── tests/                    # pytest; Graph HTTP is mocked
└── .github/workflows/tests.yml
```

## Requirements

- Python 3.10 or later
- For the Graph route: a Microsoft 365 work or school account that can open the shared calendar, plus an Azure app registration
- For the export route: classic Outlook (or another tool) that can write a CSV or ICS calendar file

## Install

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# Linux or macOS:
source .venv/bin/activate

pip install -e ".[dev]"
```

`pip install -r requirements.txt` is enough if you only need to run the refresh, not the tests.

## Configure

Copy the example environment file and edit it. Secrets stay in `.env`, which is gitignored.

```bash
cp .env.example .env
```

| Variable | Purpose |
| --- | --- |
| `AZURE_TENANT_ID` | Directory (tenant) ID from the app registration. |
| `AZURE_CLIENT_ID` | Application (client) ID. |
| `AZURE_CLIENT_SECRET` | Required only for `client_credentials`. |
| `GRAPH_AUTH_MODE` | `device_code` (interactive) or `client_credentials` (app-only). |
| `CALENDAR_OWNER` | Mailbox that owns the calendar, for example `planner@example.com`. |
| `CALENDAR_NAME` | Calendar display name. Leave blank for the default calendar. |
| `EXPORT_DIR` | Folder that holds a dropped CSV or ICS file. Default: `sample_data/exports`. |
| `OUTPUT_PATH` | Workbook path. Default: `output/production_schedule.xlsx`. |
| `SUBJECT_DELIMITER` | Text between subject fields. Default: ` \| `. |
| `SUBJECT_FIELDS` | Comma-separated field names. Default: `line,job_code,quantity,job_type`. |
| `DISPLAY_TIMEZONE` | IANA time zone used when writing Excel times. Default: `UTC`. |

### Graph route

Follow [docs/azure-app-registration.md](docs/azure-app-registration.md) to register the app. In short:

1. Create an app registration in Microsoft Entra ID.
2. Enable **Allow public client flows** if you use device-code sign-in.
3. Add delegated Microsoft Graph permissions `Calendars.Read` and `Calendars.Read.Shared`.
4. Share the calendar with the account that will sign in, and accept the share in Outlook.
5. Put the tenant ID, client ID, calendar owner, and calendar name in `.env`.

Device-code flow prints a URL and a short code. After the first successful sign-in, a local token cache is reused until it expires. The cache file is gitignored.

For an unattended job, set `GRAPH_AUTH_MODE=client_credentials`, add a client secret, and grant the application permission `Calendars.Read`. Restrict that app to the shared mailbox with an Exchange application access policy. Application permissions are broader than delegated ones, so use them only when a signed-in user is not practical.

### Export route

When Graph consent or app registration is not available:

1. In classic Outlook, open the shared calendar.
2. Use **File > Open & Export > Import/Export > Export to a file**.
3. Choose **Comma Separated Values** or **iCalendar**, pick the date range, and save the file into `EXPORT_DIR`.
4. Run the refresh with `--source export`.

If both a CSV and an ICS file are in the folder, the newest CSV is used. Pass `--export-file` to read a specific file.

The repository already includes TEST exports under `sample_data/exports/`, including subjects that fail the convention. Recreate them with:

```bash
python sample_data/generate_exports.py
```

## Run

Refresh from the TEST export files (no Microsoft account required):

```bash
python -m outlook_schedule refresh --source export --from 2027-01-01 --to 2027-01-31
```

Preview the same range without writing a workbook:

```bash
python -m outlook_schedule refresh --source export --from 2027-01-01 --to 2027-01-31 --dry-run
```

Read one export file explicitly:

```bash
python -m outlook_schedule refresh --source export --export-file sample_data/exports/production_calendar.ics --from 2027-01-01 --to 2027-01-31
```

Refresh from Microsoft Graph after `.env` is filled in:

```bash
python -m outlook_schedule refresh --source graph --from 2027-01-01 --to 2027-01-31
```

If `--from` and `--to` are omitted, the CLI uses the current calendar month. `--output` overrides `OUTPUT_PATH`.

On Windows, double-click `scripts/refresh.bat` or `scripts/refresh.cmd` to refresh from the export folder. The script uses the current month, so point `EXPORT_DIR` at a file that covers those dates, or run the Python command with an explicit range.

The workbook contains:

- **Entries** — every event in range, with parsed columns, the original subject, and a Parsed flag.
- **Exceptions** — only the rows whose subjects did not match the convention, with the reason.

## Subject convention

Default subjects look like this:

```
L1 | JOB-104 | 500 | Full run
MAINT | WO-88 | 1 | Preventive
```

Change the delimiter or field list in `.env` if the team uses a different pattern. Quantity is stored as a whole number. Any other field stays text.

Examples that land on Exceptions with the TEST data:

- `Line 3 setup` — not enough fields
- `L1 | JOB-301 | lots | Full run` — quantity is not a number
- `L2 |  | 40 | Inspection` — job code is empty

## Excel without Python

Two no-code or low-code options are documented in [docs/powerquery/README.md](docs/powerquery/README.md):

- **Power Query.** Paste [docs/powerquery/calendar_export.pq](docs/powerquery/calendar_export.pq) into the Advanced Editor, point it at the CSV export, then use **Data > Refresh All** after replacing the file.
- **Microsoft Exchange connector.** In Excel, **Data > Get Data > From Online Services > From Microsoft Exchange Online** can load a mailbox calendar after sign-in. That connector does not apply this subject convention or the Exceptions sheet.

## Test

Tests do not call Microsoft Graph or any other network service. Graph responses are mocked.

```bash
pytest
```

GitHub Actions runs the same suite on Python 3.10 and 3.12.

## Known limitations

- **Shared-calendar permissions.** Graph can read a shared calendar only after the owner has shared it and the recipient can open it. `Calendars.Read.Shared` does not bypass Exchange sharing. A calendar that appears in Outlook on the web may still be missing from `/me/calendars` until it is added.
- **Calendar name matching.** The Graph route looks for an exact `CALENDAR_NAME`. A renamed calendar, or two calendars with the same name, needs a config update.
- **Application permissions.** Client-credentials auth can read mailboxes the tenant allows. Limit the app with an access policy. This tool never writes to the calendar.
- **Recurring events.** Graph `calendarView` returns expanded occurrences in the requested range. The ICS reader returns the master VEVENT only and does not expand `RRULE`. Outlook CSV export usually writes the instances the wizard was asked to include; behaviour depends on the Outlook version and the export options.
- **Time zones.** CSV exports are wall-clock times with no zone. This tool treats those values as UTC unless you change the readers. ICS files may carry `TZID` values; they are converted to UTC, then written in `DISPLAY_TIMEZONE`. Graph is requested in UTC through the `Prefer: outlook.timezone` header. All-day events are stored as dates with empty start and end times.
- **New Outlook.** The new Outlook app does not offer the classic CSV/ICS export wizard. Use Graph, classic Outlook, or another export tool for the fallback route.
- **Locale.** The CSV reader accepts common US, ISO, and day-first dates, but an unusual Outlook locale can still produce a header or date spelling the parser does not recognise.
- **Private items.** A shared calendar may hide private appointment details. Those events can arrive with a blank or placeholder subject and will be flagged as exceptions.
- **One calendar per refresh.** The CLI reads one named calendar (or the default calendar). It does not merge several calendars in one run.

## Related projects

- [weekly-email-report](https://github.com/HaydenKSmith/weekly-email-report): Build a weekly operations summary with charts and email it on a schedule.
- [excel-report-automation](https://github.com/HaydenKSmith/excel-report-automation): Consolidate weekly site timesheets from several Excel workbooks into one validated master workbook.
- [excel-to-sql-pipeline](https://github.com/HaydenKSmith/excel-to-sql-pipeline): Load messy Excel workbooks into a validated SQLite or PostgreSQL database.

## License

MIT. See [LICENSE](LICENSE).
