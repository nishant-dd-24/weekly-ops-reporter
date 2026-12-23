# Weekly Ops Reporter

Turns two weekly order exports and a category list into an Excel dashboard and an email that says how the week went and which orders need someone today. It runs from one command, or inside Google Sheets every Monday morning.

![Dashboard preview built from the sample data](docs/dashboard_preview.png)

## Problem solved

Weekly reports often start with a few CSV exports that don't quite agree: three date formats, amounts stored as text, repeated orders, blank lines. Someone fixes them by hand, rebuilds the same formulas, and pastes the result into an email. Problem orders are easy to miss along the way.

This project does that work the same way every week:

- **Cleans** both exports and accounts for every row it dropped or set aside.
- **Calculates** revenue, orders, average order value and fulfillment rate, each compared with the previous week.
- **Flags** pending orders older than 5 days, invalid rows, and revenue drops of more than 10%.
- **Delivers** a three-tab workbook with live formulas and a chart, plus an email digest that reads well on a phone.

## Quickstart

You need Python 3.11 or newer. From the project folder:

```bash
python3 -m venv .venv && source .venv/bin/activate && pip install -r requirements.txt
python scripts/generate_messy_csvs.py
python -m ops_reporter.cli --input-dir ./samples --as-of 2026-12-23
```

On Windows, activate with `.venv\Scripts\activate`.

The files land in `output/`:

| File | Contents |
| --- | --- |
| `weekly_ops_dashboard.xlsx` | `Executive_KPIs`, `Anomalies_Action_List` and `Cleaned_Orders` tabs |
| `weekly_digest.html` | The email, ready to open in a browser |
| `sent_log.jsonl` | One line per digest: subject, recipients, revenue, anomaly count |

Nothing is emailed by default. If Excel opens the workbook in Protected View, choose **Enable Editing** so that it calculates the formulas.

To report on your own data, put `orders_current_week.csv`, `orders_prev_week.csv` and `categories_lookup.csv` in one folder and pass it as `--input-dir`. Leave out `--as-of` to use today's date.

| File | Required columns |
| --- | --- |
| Both order files | `order_id`, `order_date`, `customer`, `sku`, `amount`, `status` |
| Category file | `sku`, `product`, `category` |

Column order, casing and extra columns don't matter.

## Architecture

![How three CSV exports become a dashboard and an email](docs/architecture.png)

| Module | Job |
| --- | --- |
| `cleaner.py` | Reads the CSVs, normalizes and deduplicates rows, keeps the row audit |
| `analytics.py` | KPIs, week-over-week changes and anomaly rules |
| `workbook.py` | Builds the Excel file with formulas over `Cleaned_Orders` |
| `digest.py` | Renders the email, sends or logs it |
| `config.py`, `theme.py`, `cli.py` | Settings, shared colors and fonts, command line |
| `apps_script/Code.gs` | The same cleaning and anomaly rules for Google Sheets |

The diagram source is [docs/architecture.mmd](docs/architecture.mmd).

## Dirty-data safeguards

| In the export | What happens |
| --- | --- |
| `2026-12-21`, `12/20/2026`, `19-Dec-2026` | Stored as ISO dates. Slash dates are month first. Any other format is set aside, not guessed. |
| `"$1,250.00"`, `(50.00)`, `-50` | Read to the cent. An amount such as `1.250,00` is set aside, not misread. |
| `"  shipped "`, `Canceled` | Mapped to `SHIPPED`, `PENDING`, `CANCELLED` or `REFUNDED`. |
| Blank rows | Dropped and counted. |
| The same order ID twice in one week | One row kept: valid before invalid, then the latest date, then the last in the file. |
| Zero, negative or unreadable values | Left out of every KPI and listed in `Anomalies_Action_List` with the file and line number. |
| Text that starts with `=`, `+`, `-` or `@` | Stays text and cannot run as a formula. |
| A missing file or column, or a file that is not UTF-8 | The run stops and says what to fix. |

The audit on the first tab checks that rows read = blank + duplicates + quarantined + clean.

### How the numbers are defined

- **Revenue** is the sum of shipped and pending orders. **Cancelled and refunded orders are left out**, and so are rows with a zero, negative or unreadable value. To change which statuses are left out, edit `NON_REVENUE_STATUSES` in `analytics.py` and `Code.gs`, along with the definitions shown to readers.
- **Orders** counts all valid orders, including cancelled and refunded ones.
- **Average order value** is revenue divided by the orders that count towards it.
- **Fulfillment rate** is shipped orders divided by all valid orders.
- **Week-over-week change** is relative for every metric. A fulfillment rate that goes from 80% to 50% shows as -37.5%. It shows `n/a` if the previous week is zero.
- **Stalled orders** are pending orders in the current export that are more than 5 days old. They still count towards revenue.

## Sending real email

Copy `.env.example` to `.env`, set `MODE=live`, and fill in the `SMTP_*` values. The digest goes out with the workbook attached. If the send fails, the command prints the reason, exits with an error code, and does not log the digest as sent.

| Setting | Default | Meaning |
| --- | --- | --- |
| `MODE` | `mock` | `live` also sends the email |
| `STALLED_DAYS_THRESHOLD` | `5` | Flag pending orders older than this many days |
| `REVENUE_DROP_THRESHOLD_PCT` | `10` | Flag weekly revenue drops larger than this |

## Deploying the Google Sheets version

`apps_script/Code.gs` reads the same three files from a Drive folder, fills the `Cleaned_Orders` and `Anomalies_Action_List` tabs, and emails the digest from your Google account. It does not build the KPI tab or the chart.

1. Put the three CSV files in a Drive folder. Copy the folder ID, which is the last part of its URL.
2. Turn on the Apps Script API at [script.google.com/home/usersettings](https://script.google.com/home/usersettings).
3. Create a spreadsheet with the script attached and upload the code with [clasp](https://github.com/google/clasp):

   ```bash
   npm install -g @google/clasp
   clasp login
   cd apps_script
   clasp create-script --type sheets --title "Weekly Ops Report"
   git restore appsscript.json
   clasp push --force
   clasp open-script
   ```

   `create-script` downloads a blank manifest over the one in this folder, and `git restore` brings it back.
4. In the script editor, open **Project Settings > Script Properties** and add `CSV_FOLDER_ID` and `DIGEST_RECIPIENTS` (comma-separated). `STALLED_DAYS_THRESHOLD` and `REVENUE_DROP_THRESHOLD_PCT` are optional.
5. Run `runWeeklyOpsSync` once, approve the permissions, and check the sheet and the email.
6. Run `installMondayTrigger` to schedule it for Mondays between 8 and 9 AM. The time zone is set in `appsscript.json`.

Replace the CSV files in the folder each week. If two files share a name, the most recently updated one is used.

## Tests

```bash
pytest -v tests/test_reporter.py
```

Five tests cover the Python version: cleaning and deduplication, KPI figures worked out by hand, the anomaly rules, the workbook's formulas and chart, and the digest with its send log.
