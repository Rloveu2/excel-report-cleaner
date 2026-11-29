# excel-report-cleaner
Python tool that cleans messy sales CSV/Excel files (dates, duplicates, white space, price text) and generates a formatted Excel report with summaries and charts.
# Excel/CSV Report Cleaner & Summarizer

Turn a messy sales spreadsheet into a clean, formatted Excel report in seconds. No more fixing dates, trimming spaces or deleting duplicates by hand.

> **Saves hours of manual spreadsheet cleanup every week.**

[Before: messy CSV]

<img width="537" height="627" alt="Screenshot 2026-11-29 150247" src="https://github.com/user-attachments/assets/7cf6a140-4126-4dfc-acc6-17825ba9f018" />
<img width="532" height="623" alt="Screenshot 2026-11-29 150304" src="https://github.com/user-attachments/assets/0b204ab5-d1a2-4ac0-a25a-511c4b9691db" />
<img width="565" height="620" alt="Screenshot 2026-11-29 150321" src="https://github.com/user-attachments/assets/6596d1dc-0373-4455-af5d-39fd80be01b4" />
<img width="592" height="617" alt="Screenshot 2026-11-29 150331" src="https://github.com/user-attachments/assets/c7f90520-87cf-4fdb-a89f-d1d0c55419aa" />


[After: finished report]

<img width="684" height="266" alt="Screenshot after" src="https://github.com/user-attachments/assets/cd8638e5-3776-4bb1-a62f-3fdd79fa889f" />



## The problem

Exported sales data is rarely ready to use. A typical file has:

- Dates in four different formats (`2026-03-14`, `14/03/2026`, `Mar 14, 2026`, `03-14-26`)
- Prices stored as text (`$1,299.00`)
- Inconsistent capitalization and stray spaces (`"  north "`, `"NORTH"`, `"North"`)
- Duplicate rows and blank cells

## What this tool does

1. **Cleans the data**
   - Tidies column names (`" Order Date "` becomes `order_date`)
   - Trims whitespace and standardizes text casing
   - Converts every date format into a real date
   - Converts price text into numbers
   - Removes exact duplicate rows
   - Drops rows missing a date, quantity or price
2. **Calculates revenue** (quantity x unit price) for every order
3. **Builds a summary report** in a formatted Excel workbook

### Example run on the included sample data

```
Done! 128 raw rows -> 95 clean rows
  - Duplicate rows removed: 8
  - Rows dropped (missing date, quantity or price): 25
Report saved to clean_report.xlsx
```

## Output

The script creates one Excel file with five sheets:

| Sheet | Contents |
|---|---|
| **Overview** | Row counts before and after cleaning, total revenue, average order value, date range |
| **By Region** | Orders, units, revenue and average order value per region, plus a revenue bar chart |
| **By Product** | The same breakdown per product |
| **By Month** | The same breakdown per month |
| **Clean Data** | The full cleaned dataset with proper date and currency formatting |

## Quick start

**Requirements:** Python 3.9+

```bash
# 1. Install dependencies
pip install -r requirements.txt

# 2. (Optional) Generate a messy sample file to try it out
python make_sample_data.py

# 3. Run the cleaner
python clean_report.py messy_sales.csv -o clean_report.xlsx
```

Both `.csv` and Excel (`.xlsx`) files work as input:

```bash
python clean_report.py my_export.xlsx -o my_report.xlsx
```

If you leave out `-o`, the report is saved as `clean_report.xlsx`.

## Expected input columns

The script expects these columns. Capitalization and spacing don't matter, because headers are normalized automatically.

| Column | Example |
|---|---|
| Order Date | `Mar 14, 2026` |
| Customer | `acme corp` |
| Region | `north` |
| Product | `Laptop` |
| Quantity | `3` |
| Unit Price | `$899.99` |
| Status | `Paid` |

Working with different column names? Edit the `clean()` and `build_summaries()` functions in `clean_report.py`. The cleaning steps are short and commented, so adapting them to a new dataset is quick.

## Project structure

```
report_cleaner/
├── clean_report.py        # Main script: clean, summarize, export
├── make_sample_data.py    # Generates a messy sample CSV for testing
├── messy_sales.csv        # Sample input
├── clean_report.xlsx      # Sample output
├── requirements.txt
└── README.md
```

## Built with

- [pandas](https://pandas.pydata.org/) for data cleaning and aggregation
- [openpyxl](https://openpyxl.readthedocs.io/) for Excel formatting and charts

## Need something similar?

I build custom data cleaning and reporting automations for spreadsheets, CSV exports and recurring reports. Get in touch:

- **Fiverr:** _your profile link_
- **Upwork:** _your profile link_
- **Email:** _prashuram2nd@gmail.com_

## License

MIT. Free to use and adapt.

