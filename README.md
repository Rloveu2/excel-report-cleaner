# excel-report-cleaner
Python tool that cleans messy sales CSV/Excel files (dates, duplicates, white space, price text) and generates a formatted Excel report with summaries and charts.
# Excel/CSV Report Cleaner & Summarizer

Turn a messy sales spreadsheet into a clean, formatted Excel report in seconds. No more fixing dates, trimming spaces or deleting duplicates by hand.

> **Saves hours of manual spreadsheet cleanup every week.**

[Before: messy CSV]

<img width="1551" height="790" alt="Screenshot 2026-12-04 205045" src="https://github.com/user-attachments/assets/ccef3c73-fe7a-4785-892c-dd2741790a7b" />
<img width="1547" height="737" alt="Screenshot 2026-12-04 205112" src="https://github.com/user-attachments/assets/de38e3c8-0324-433d-add5-5a9dd0c010a9" />
<img width="1548" height="761" alt="Screenshot 2026-12-04 205144" src="https://github.com/user-attachments/assets/e804de07-5c17-416b-8da0-bfd22cbb9db5" />
<img width="1552" height="761" alt="Screenshot 2026-12-04 205200" src="https://github.com/user-attachments/assets/1e704cbf-8c15-4a90-9ad8-b5abf3352f2e" />
<img width="1545" height="755" alt="Screenshot 2026-12-04 205219" src="https://github.com/user-attachments/assets/7d9e2ff2-efdd-4035-ad97-845109dac0a6" />


[After: finished report]

<img width="557" height="365" alt="Screenshot 2026-12-04 205414" src="https://github.com/user-attachments/assets/b4bc1601-ea2b-415d-8226-8d69f5a1c911" />
<img width="1043" height="413" alt="Screenshot 2026-12-04 205423" src="https://github.com/user-attachments/assets/9aae6cd7-2684-4ded-9d6b-5922f6136267" />
<img width="1393" height="392" alt="Screenshot 2026-12-04 205433" src="https://github.com/user-attachments/assets/2351e69d-bade-4551-b4d0-83ef1a151e9b" />
<img width="808" height="195" alt="Screenshot 2026-12-04 205442" src="https://github.com/user-attachments/assets/19d66493-c159-417d-a489-4aec72de1492" />
<img width="687" height="435" alt="Screenshot 2026-12-04 205513" src="https://github.com/user-attachments/assets/7dbd3734-e7c9-41d4-a05f-0a94848c94fd" />
<img width="1432" height="510" alt="Screenshot 2026-12-04 205523" src="https://github.com/user-attachments/assets/97830594-911b-485c-a464-5024aa8d60ab" />
<img width="1682" height="777" alt="Screenshot 2026-12-04 205543" src="https://github.com/user-attachments/assets/e3eb6362-379d-494c-bef5-903335b14e4e" />
<img width="1681" height="777" alt="Screenshot 2026-12-04 205559" src="https://github.com/user-attachments/assets/69281bef-fd8a-4877-a59f-ec93ee508d70" />
<img width="1686" height="780" alt="Screenshot 2026-12-04 205630" src="https://github.com/user-attachments/assets/4023ff2a-1dc2-4c3d-b92e-22b9d90cfd64" />
<img width="1683" height="777" alt="Screenshot 2026-12-04 205646" src="https://github.com/user-attachments/assets/364a17fc-c6ae-4907-a77b-9ca96970f207" />
<img width="1683" height="753" alt="Screenshot 2026-12-04 205702" src="https://github.com/user-attachments/assets/da34834b-e0e8-40a0-8ec4-6f0e1bc4a652" />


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

- **Fiverr:** _[http://www.fiverr.com/s/Zod4pxY]_
- **Upwork:** _your profile link_
- **Email:** _rammajhi240@gmail.com_

## License

MIT. Free to use and adapt.

