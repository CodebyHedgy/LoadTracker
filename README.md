# LoadTracker

A Power Automate Desktop (PAD) flow that turns a raw TMS load export and a carrier tracking export into a formatted daily report, with a plain-English **Current location** for every load.

One click replaces a manual, row-by-row lookup: the flow formats the TMS export with an existing VBA macro, matches each load to its latest carrier update, writes the location text, saves a versioned report and emails the result.

> This repository contains a portfolio version built outside work on a personal Microsoft 365 tenant. All data is recreated dummy data; no employer data is used.

## At a glance

| Item | Detail |
| --- | --- |
| Type | Desktop process automation (RPA) |
| Tools | Power Automate Desktop, Excel with VBA, classic Outlook |
| Inputs | `tms_export_MM_DD_YY.xlsx` (15 columns), `tracking_export_MM_DD_YY.xlsx` (9 columns) |
| Output | `tms_export_Formatted_MM_DD_YY.xlsx`, versioned `_v2`, `_v3` on same-day re-runs |
| Volume | Up to 200 loads per run |
| Notifications | Email on success, on each stop condition and on failure |
| Tests | 7 of 7 test cases pass ([test plan](docs/test-plan.md)) |

## Impact

The report is needed every hour, 24 hours a day, 7 days a week. A manual formatting and tracking refresh takes about 23 minutes; the figures below use a conservative 15 minutes.

| Period | Time saved (at 15 min per hourly refresh) |
| --- | --- |
| Day | 6 hours |
| Week | 42 hours |
| Year | about 2,184 hours |

The flow runs on demand today; hourly 24/7 scheduling is the planned next step. A separate version of the flow is in use at work, where 5 people rely on the report.

## How it works

```mermaid
flowchart TD
    subgraph MB["Main block (On block error)"]
        S1["1. Find TMS file<br/>newest tms_export*.xlsx, not Formatted"]
        S2["2. Find tracking file<br/>newest tracking_export*.xlsx, one 30 s retry"]
        S3["3. Read tracking data<br/>sheet Tracking into TrkData"]
        S4["4. Run VBA formatter<br/>archive raw copy, run FormatTMSExport"]
        S5["5. Match loads, build text<br/>latest LastUpdate per load"]
        S6["6. Write, save, archive<br/>column B, versioned Save As, move files"]
        S7["7. Email: Process complete"]
        S1 --> S2 --> S3 --> S4 --> S5 --> S6 --> S7
    end
    S1 -- none --> X1["Stop and email:<br/>no TMS file"]
    S2 -- none --> X2["Stop and email:<br/>no tracking file"]
    MB -- any error --> EH["Error handler<br/>email FAILED with file, step, error<br/>close open workbooks, stop"]
```

### Folder layout (on the PC that runs the flow)

```
LoadTracker\
├── Incoming\     drop tms_export_*.xlsx and tracking_export_*.xlsx here, then click Run
├── Processed\    raw TMS copy and tracking file after a successful run
├── Output\       tms_export_Formatted_MM_DD_YY.xlsx (_v2, _v3 on same-day re-runs)
└── Macros\       TMSformatter_Macroworkbook.xlsm (Excel Trusted Location)
```

## Business rules

**Matching**

- Key: `LoadNumber` only, trimmed, case-insensitive, whole-cell match.
- Several tracking rows for one load: the row with the latest `LastUpdate` wins.
- No match: `Not tracking`.

**Location text**

| Case | Result |
| --- | --- |
| In transit or dispatched | `In Greensboro, NC as of 12/15 16:19 ET` |
| Delivered | `Delivered in Charlotte, NC as of 12/15 07:37 ET` (uses `DeliveredTime`, falls back to `LastUpdate`) |
| City missing | `In NC as of 12/15 16:19 ET` |
| Date missing | `In Greensboro, NC ET` |
| Time zone missing | `In Greensboro, NC as of 12/15 16:19` |
| City and state missing, date present | `Location unknown as of 12/15 16:19 ET` |
| City, state and date all missing | `Not tracking` |

Dates use `MM/dd HH:mm`, 24-hour, no year. The time zone is a label only.

## Technical challenges solved

| Challenge | Cause | Solution |
| --- | --- | --- |
| Notification channel | A Teams webhook returned HTTP 202 but posted nothing; SMTP password sign-in is blocked by Microsoft | Email through the classic Outlook desktop client, in a reusable `Notify` subflow |
| Macro not found | The module was `Formatter`; the procedure is `FormatTMSExport` | Call the procedure: `'TMSformatter_Macroworkbook.xlsm'!FormatTMSExport` |
| Macro acts on another workbook | The VBA formats the active workbook | Open the macro workbook and the TMS file in one Excel process, TMS file last |
| Row lookup failed | Data table search returns row numbers as text | Convert each row index to a number before indexing |
| Wrong latest update | Dates read as text compare alphabetically | Read the tracking file as typed values |
| Partial load-number matches | Default search matches substrings | Whole-cell, case-insensitive matching |
| Lost spaces in output text | PAD trims leading spaces from typed values | Build the suffix with an expression: `' ' + Tz` |
| Same-day re-runs | Save would overwrite the earlier report | Count existing files for the date and append `_v<count+1>` |
| Clean failure | An error could leave Excel open and files half-moved | One error block, a `StepName` tracker, open-workbook flags and an error handler |

## Repository contents

| Path | Contents |
| --- | --- |
| [`flow/Main.txt`](flow/Main.txt) | PAD code of the Main subflow (reference) |
| [`flow/Notify.txt`](flow/Notify.txt) | PAD code of the Notify subflow (reference) |
| [`vba/`](vba/) | The `Formatter` VBA module |
| [`sample-data/`](sample-data/) | Dummy input files and a sample output |
| [`docs/test-plan.md`](docs/test-plan.md) | Test cases and results |
| [`docs/images/`](docs/images/) | Screenshots |

The `.txt` files are the code PAD shows when actions are copied from the designer. They document the flow; the flow itself was built action by action in the PAD designer.

## Setup

1. Install Power Automate Desktop and use classic Outlook (the PAD Outlook actions do not support the new Outlook).
2. Create the folder layout above and add `Macros` as an Excel Trusted Location.
3. Import `vba/TMS_ExportFormatter.bas` into `TMSformatter_Macroworkbook.xlsm`.
4. Build the `Main` and `Notify` subflows using `flow/*.txt` as the reference. Set `BaseFolder` to your folder, and the Outlook account and recipient in `Notify`.
5. Put the sample files in `Incoming` and click **Run**.

## Future improvements

- **Hourly 24/7 scheduling:** run unattended every hour.
- **Multi-company use:** one run covers several companies under a parent company, and the flow can be configured for another parent company.
- **Finer location detail:** report at the customer's child level, so one customer with several locations gets a status per location.
- **Rolling pickup window:** change the macro's fixed demo window to `Date` and `Date + 1`.
- **Run log and exception list:** an audit CSV per run, and a sheet of `Not tracking` loads for carrier follow-up.
