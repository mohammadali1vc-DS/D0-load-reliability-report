# D0 Load Reliability Report

Builds an hourly D0 pickup report for the EXT FM team and emails it as HTML tables plus Excel and CSV attachments.

## What it does

1. Reads the latest download link and timestamp from a Google Sheet log.
2. Downloads the CSV and filters it to valid, unbagged pickup requests from the last 10 days.
3. Adds Zone and Hub names from a facility mapping file.
4. Builds 5 summary tables (below).
5. Writes a styled Excel workbook and an HTML email body.
6. Emails the report with attachments, then records that it was sent.

```
Google Sheet log ─► Download CSV ─► Clean + filter ─► Map zone/hub ─► 5 pivot tables ─► Excel + HTML email ─► SMTP
```

## Summary tables

| # | Table | Scope |
| :--- | :--- | :--- |
| 1 | D0 Load by Zone and status | Today (falls back to the latest date in the data) |
| 2 | Total Picked by Zone | Last 10 days |
| 3 | Pendency by Zone (`created`, `out_for_pickup`, `pickup_reattempt`) | Last 10 days |
| 4 | Top 20 hubs with high `created` | Last 10 days |
| 5 | Top 15 hubs with high `out_for_pickup` | Last 10 days |

## Data rules

- Keep only `pr_zone_type = unbagged`.
- Drop tracking IDs starting with `FMP`, `MLA`, or a digit.
- Keep only rows created in the last 10 days (`pr_created_at`).
- Treat `received_at_seller`, `dispatched_to_ph` and `dispatched_to_mh` as **picked**.
- Drop `cancelled`.
- Dates with year 1970 are treated as empty.

## Safety guards

| Guard | Behavior |
| :--- | :--- |
| **Operating window** | Runs only between 14:00 and 20:00 local time |
| **Single instance** | A Windows mutex stops two runs overlapping |
| **Same data hour** | Skips if a report for the same data hour was already sent (`sent_<date>_<hour>.flag`) |
| **Minimum gap** | Skips if the last email was under 55 minutes ago (`last_sent_time.txt`) |

Because of the guards, you can schedule the script to run often (for example every 15 minutes). It only sends when fresh data is available.

## Requirements

- **Windows** (the mutex uses `ctypes.windll`)
- Python 3.10+
- Access to the Google Sheet through a service account

```bash
pip install pandas openpyxl pygsheets requests
```

## Files needed in the working folder

| File | Purpose |
| :--- | :--- |
| `<service-account>.json` | Google service-account key with read access to the log sheet |
| `Facility_Mapper.csv` | Columns: `facility_id`, `Zone`, `state`, `facility_name` |

The Google Sheet's first tab must have the columns `Time` and `Link`. The last row is used.

If `Facility_Mapper.csv` is missing, zone and hub columns are skipped and tables 1 to 5 will fail, so keep it in place.

## Configuration

Edit these in `run_pipeline()`:

| Setting | Meaning |
| :--- | :--- |
| `working_dir` | Folder for all inputs and outputs |
| `single_sheet_id` | Google Sheet ID of the log |
| `RECIPIENTS` | Email distribution list |
| `now.hour` check | Operating window (default 14 to 20) |
| `55` (minutes) | Minimum gap between emails |

### Credentials

Don't hardcode the password. Set environment variables:

```bash
setx REPORT_SENDER "you@example.com"
setx REPORT_APP_PASSWORD "your-app-password"
```

Then read them with `os.environ[...]` in the script.

## Usage

```bash
python EXT_D0_Reliability.py
```

To automate, create a Windows Task Scheduler task that runs the command every 15 to 30 minutes.

## Output

Files saved in `working_dir`:

| File | Contents |
| :--- | :--- |
| `DO_Report.csv` | Raw download |
| `Full_Unbagged_Data.csv` | All unbagged rows before ID and date filters |
| `FM cut.csv` | Cleaned, mapped dataset (**attached to the email**) |
| `Final_Summary.xlsx` | Styled workbook with the 5 tables (**attached to the email**) |
| `sent_*.flag`, `last_sent_time.txt` | Duplicate-send guards |

Email subject: `EXT FM: D0 Attempt Breach View | <DD-MM-YYYY> | Data Updated Till: <HH:MM>`

## Troubleshooting

| Message | Meaning / fix |
| :--- | :--- |
| `RUN BLOCKED ... outside operations` | Outside the operating window |
| `Another instance already running` | A previous run is still active |
| `Already sent for hour ...` | Expected. Delete the `.flag` file to force a resend. |
| `Minimum 55 mins required` | Expected. Delete `last_sent_time.txt` to force a resend. |
| `Critical failure retrieving Google Sheet data` | Bad key file, or the sheet isn't shared with the service account |
| `Failed download with HTTP status` | The link expired or the server is unreachable |
| `SMTP failure` | Wrong app password or blocked network |

## Notes

- Add `*.json`, `*.csv`, `*.xlsx`, `*.flag` and `last_sent_time.txt` to `.gitignore`. The attachments contain operational data.
- Delete the large commented-out copy of the old script at the bottom of the file before publishing.
