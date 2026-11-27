# Sales Report Automation (Excel/CSV → one formatted report)

Turns a folder of messy sales exports, one per branch and each in its own format, into a **single client-ready Excel report** with KPIs, charts, summaries and a log of every bad row, in about one second.

This kind of report usually takes someone hours of copy-paste every month. This script does it in one command.

## The problem it solves

Each branch exports data differently:

| File | Quirks |
|---|---|
| `Lahore.xlsx` | Product names spelled inconsistently (`wireless mouse`, `  Wireless Mouse `, `WIRELESS MOUSE`), duplicate entries, a blank row |
| `Karachi.csv` | Different column names (`item`, `quantity`, `segment`), `dd/mm/yyyy` dates, prices as text (`Rs 1,800`), missing quantities |
| `Islamabad.xlsx` | Title rows above the real header, ISO dates, `N/A` dates, returns logged as negative quantities |

## What the script does

1. **Reads every `.xlsx`/`.csv` in a folder** and **auto-detects the header row**, even when title rows sit above it
2. **Maps different column names** to one standard schema (`Order Date` / `date` / `Sale Date` → `date`)
3. **Cleans the data:** unifies product spelling, parses mixed date formats correctly (`dd/mm` vs ISO), converts `Rs 1,800` to `1800`, trims whitespace
4. **Validates every row** and moves bad rows to a *Data Issues* sheet, with the source file, the exact row number and the original values, so nothing is silently lost
5. **Removes exact duplicates**
6. **Builds the report**

## Output: `reports/Sales_Report_<date>.xlsx`

| Sheet | Contents |
|---|---|
| **Summary** | KPIs (revenue, orders, units, average order value), revenue by branch and by customer type, bar chart and monthly trend line chart |
| **Monthly** | Revenue per month for each branch, with totals |
| **Products** | Units, orders, revenue, average price and share for each product, with a chart |
| **Clean Data** | All merged, cleaned rows, traceable back to source file and row |
| **Data Issues** | Every rejected row and the reason it was rejected |

Sample run on the demo data:

```
INFO    Read Islamabad.xlsx     300 rows
INFO    Read Karachi.csv        384 rows
INFO    Read Lahore.xlsx        426 rows

Rows read: 1110  |  clean: 1092  |  flagged: 17  |  blank: 1
Issues: {'Exact duplicate (removed)': 9, 'Zero/negative quantity (return?)': 3,
         'Missing quantity': 3, 'Invalid or missing date': 2}
Total revenue: PKR 36,575,948
```

See [`reports/Sales_Report_Sample.xlsx`](reports/Sales_Report_Sample.xlsx).

## Usage

```bash
pip install -r requirements.txt

python generate_sample_data.py     # creates the messy demo files in sample_data/
python report.py                   # sample_data/ -> reports/Sales_Report_<today>.xlsx
python report.py --input "D:/exports/November" --output "reports/November.xlsx"
```

Adding a new column spelling is a one-line change in `ALIASES` at the top of `report.py`.

## Tech stack

Python 3 · pandas · openpyxl (styling and native Excel charts)

## Need something like this?

I automate repetitive Excel and CSV work: merging files, cleaning data, building recurring reports, and connecting to Google Sheets or APIs. Send me a sample file and I'll tell you what can be automated.
