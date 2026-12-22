# KE Daily Report Automation

Builds the daily network operations report for a 33kV / 11kV electricity
distribution network. It turns hourly load-reading sheets and interruption logs
into a checked Excel dashboard, an interactive HTML dashboard and a ready-to-send
management email.

This repository holds **code only**. No readings, workbooks, templates, sheet
IDs, staff addresses or real MYTO and tariff figures are included.

## What it produces

For each report date, in `output/`:

| File | Contents |
| --- | --- |
| `KE_Network_Dashboard_<date>.xlsx` | Load, energy, interruptions, supply compliance and feeder detail |
| `KE_Network_Dashboard_<date>.html` | Self-contained interactive dashboard |
| `Daily_Report_Email_<date>.txt` | Management summary, plus `email_meta_<date>.json` for the Gmail draft step |
| `Daily Interruption Data …- RawData.xlsx` | Refreshed interruption table |
| `ENERGY_ALIGNMENT_…` and `FEEDER_AVAILABILITY_HOS_…` | Monthly energy and hours-of-supply workbooks |

## How it works

1. **Fetch** the 33kV and 11kV readings and the interruption logs.
2. **Validate** that the report day exists and has a plausible number of readings.
3. **Populate** the dashboard workbook and the month-to-date ledger.
4. **Generate** the HTML dashboard and the email text.
5. **Repair and verify** the workbook before it goes out.
6. **Update** the interruption, energy alignment and feeder availability workbooks.

Workbooks that hold charts and pivot tables are edited through their XML with
JSZip. Saving them through ExcelJS would strip the charts and pivots.

## Setup

Needs Node.js 20 or later. The `.sh` scripts need Bash, and
`recalc_workbook.sh` needs LibreOffice.

```bash
npm install
cp config.example.json config.local.json
```

Fill in `config.local.json`:

| Key | Meaning |
| --- | --- |
| `emailTo`, `emailCc`, `emailSignature` | Recipients and sign-off for the email |
| `interruptionSheetId` | Google Sheet ID of the 33kV interruption log |
| `tariffPerKWh` | Tariff used for the revenue column |
| `mytoPercent` | Each region's MYTO share; must add up to 100 |
| `mytoPercentBeforeZaria` | The same, for dates before Zaria became its own region |

Without `config.local.json` the scripts run on placeholder values, so regional
MYTO, revenue and recipients are not real.

You also need your own input files, which are not included:

- `sources/33kV.xlsx`, `sources/11kV.xlsx`, `sources/interruptions.xlsx`
- `sources/area_sheets/*.xlsx`; to fetch them with `fetch_area_sheets.sh`, list
  one `<google-sheet-id> <NAME>` per line in `sources/area_sheets/_ids.txt`
- the workbook templates in `template/`
- `logo_b64.txt` (optional), the logo as a data URI

The scripts rely on the exact layout of those templates, so they will not run
end to end without them.

## Usage

```bash
node run_daily_pipeline.js                    # yesterday
node run_daily_pipeline.js 13 AUGUST 2026     # a specific day
node verify_report.js 13 AUGUST 2026          # check a finished workbook
```

`create_gmail_draft.js` turns the email into a Gmail **draft**; it never sends.
It needs a one-time setup, described in `gmail_auth.js`.

## Google Sheets scripts

`apps_script/` holds Google Apps Script files that run inside Google Sheets, not
in Node:

| Script | Purpose |
| --- | --- |
| `rollover_folder.gs`, `rollover_month_sheet.gs` | Clear entry areas and reset the date list for a new month |
| `fix_formula_errors.gs` | Find and repair broken formulas across a folder of sheets |
| `ke_11kv_sheet_protection.gs`, `ke_33kv_sheet_protection.gs` | Lock formulas and leave only the entry cells open |
| `ke_33kv_rollover_and_protection.gs` | Rollover and protection for the 33kV sheet in one menu |

The rollover scripts clear data. Test them on a copy, and set `DRY_RUN = true`
first where the script offers it.

## License

MIT. See [LICENSE](LICENSE).
