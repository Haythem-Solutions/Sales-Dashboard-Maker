# Sales Dashboard Maker

Turns a sales or orders file (CSV or Excel) into two dashboards:

- `dashboard.html`: a web page with filters that works offline and on phones
- `dashboard.xlsx`: an Excel version with charts, whose totals are live formulas

All the sample data is invented. I planned this with Claude, an AI assistant, which wrote and tested the code.

![Dashboard made from the sample data](screenshot.png)

## How to run it

You need Python 3.11 or newer.

```
python -m pip install -r requirements.txt
python dashboard.py samples/sales.csv --title "Coffee shop sales 2026"
```

The results are saved in `output/dashboard`. The original file is never changed.

The tool looks for common headings such as `Order Date`, `Total` and `Category`. If a file uses other names, say which columns to use:

```
python dashboard.py file.xlsx --date "Paid on" --amount "Value" --group "Region" --group "Sales rep"
```

Run `python dashboard.py --help` to see every option.

## What it checks

- Rows whose date or amount can't be read are left out, counted, and listed on a `Left out` sheet. They are never guessed.
- Repeated rows are removed only if they share an order number. Without one, two identical rows could be two real sales, so both are kept and you are told.
- An order that covers several rows counts as one order.
- `beans` and `Beans` are treated as the same category.
- A file that mixes £, $ or € in the amounts is refused, because adding them up would give a wrong total.
- `03/04/2026` is read as 3 April. Use `--month-first` for American dates.

## What it does not do

- It needs one row per sale, with a date and an amount.
- It reads the first sheet of an Excel file, and doesn't connect to Google Sheets. Download the sheet as a file first.
- It doesn't update itself. Run it again when there is new data.
- It doesn't make Power BI, Tableau or Looker Studio dashboards.

The web page contains the dates, amounts and categories it was made from, so share it only with people who may see them.

## Tests

```
python -m pip install -r requirements-dev.txt
python -m pytest
```
