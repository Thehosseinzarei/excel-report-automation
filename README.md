# Excel Report Automation

Drop a folder of messy Excel/CSV exports in, get one clean, formatted
management report out. Built with **Python, pandas and openpyxl** —
the kind of month-end reporting automation I build for clients who are
tired of copying numbers between spreadsheets by hand.

## The problem

Month-end sales exports arrive as a mix of `.xlsx` and `.csv` files
with duplicate orders, `NORTH` vs `North` region names, stray
whitespace, missing sales reps, and revenue stored as text like
`€1,234.50`. Cleaning that manually every month is slow and
error-prone.

## What it does

1. **Reads** every `.xlsx` / `.csv` file in `input/`
2. **Normalises** column names and text values (trim + title case)
3. **Parses** money stored as text into real numbers
4. **De-duplicates** on order ID and drops unusable rows — counting
   everything it fixes or removes
5. **Merges** all months into one dataset
6. **Builds** a formatted Excel workbook with openpyxl:
   - Summary sheet with monthly / region / product tables
   - Native Excel bar chart (revenue by month)
   - Styled headers, banded rows, currency formats
   - Clean-data sheet with filters and frozen panes

Sample run:

```
Files processed : 3
Rows read       : 3,018
Duplicates cut  : 88
Clean orders    : 2,930
Total revenue   : 4,066,703.93 EUR
Report written  : output/sales_report.xlsx
```

## Quick start

```bash
pip install -r requirements.txt
python make_sample_data.py   # messy sample exports -> input/
python automate_report.py    # formatted report -> output/sales_report.xlsx
```

To use your own data, replace the files in `input/` with exports that
have the columns `order_id, date, region, product, sales_rep,
quantity, unit_price, revenue`, or adapt `load_and_clean()` in
`automate_report.py` to your schema.

## Tests

```bash
python -m unittest discover -s tests
```

Covers `parse_money` (Anglo `€1,234.50` and European `1.234,50 €`
formats, accounting negatives, unparseable values) and the
de-duplication / row-dropping behaviour of `load_and_clean`.

## Tech

Python 3 · pandas · openpyxl (styling + native Excel charts)

## About the author

**Hossein Zarei Karyani** — big data, Python automation and SQL
reporting specialist with 12+ years of financial-services data
experience, now MSc Computer Science student at the University of
Eastern Finland, Joensuu.
[Portfolio](https://thehosseinzarei.github.io/) ·
[LinkedIn](https://www.linkedin.com/in/thehosseinzarei/)

## License

MIT
