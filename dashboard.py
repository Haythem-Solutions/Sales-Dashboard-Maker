"""Dashboard maker: turn a sales or orders file into a web page and an Excel dashboard.

Run it with:  python dashboard.py samples/sales.csv --title "Coffee shop sales"
"""

import argparse
import html
import json
import sys
from datetime import date
from pathlib import Path

import pandas as pd
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from table_io import (ToolError, clean_column_name, currency_symbols, parse_amount,
                      parse_date, read_table, replace_file, simplify, write_sheet)

TEMPLATE = Path(__file__).parent / "dashboard_template.html"
BLUE = "#257DE0"
TOP = 8  # Bars per chart. The rest are added together as "Everything else".

HEADINGS = {
    "date": ["orderdate", "date", "saledate", "invoicedate", "transactiondate"],
    "amount": ["ordertotal", "total", "amount", "revenue", "sales", "totalprice",
               "invoicetotal", "value"],
    "id": ["orderid", "ordernumber", "orderno", "invoicenumber", "invoiceno",
           "invoiceid", "transactionid"],
}
GROUP_HEADINGS = ["category", "product", "item", "service", "channel", "region",
                  "city", "salesperson", "store", "customer", "customername", "status"]


def find_column(df, wanted, kind, needed=True):
    """Find a column from the user's choice, or from headings we recognise."""
    names = {simplify(column): column for column in df.columns}
    if wanted:
        if simplify(wanted) in names:
            return names[simplify(wanted)]
        raise ToolError(f"There is no column called '{wanted}'. "
                        f"The headings are: {', '.join(df.columns)}")
    for name in HEADINGS[kind]:
        if name in names:
            return names[name]
    if needed:
        raise ToolError(f"I can't tell which column is the {kind}. Add --{kind} "
                        f"\"Column name\". The headings are: {', '.join(df.columns)}")
    return None


def tidy_labels(column):
    """Treat 'beans' and 'Beans' as one group, using the most common spelling."""
    best = {}
    for label in column.value_counts().index:
        best.setdefault(label.casefold(), label)
    return column.map(lambda label: best[label.casefold()] if label else "Not given")


def prepare(df, date_column=None, amount_column=None, groups=None, id_column=None,
            month_first=False):
    """Return (clean sales, facts about the data). Unreadable rows are set aside."""
    cleaned = df.apply(lambda column: column.str.strip())
    cleaned.columns = [clean_column_name(name) for name in df.columns]
    if not cleaned.columns.is_unique:
        raise ToolError("Two columns have the same heading. Rename one of them. "
                        f"The headings are: {', '.join(cleaned.columns)}")
    date_name = find_column(cleaned, date_column, "date")
    amount_name = find_column(cleaned, amount_column, "amount")
    id_name = find_column(cleaned, id_column, "id", needed=False)
    if groups:
        group_names = [find_column(cleaned, group, "group") for group in groups]
    else:
        names = {simplify(column): column for column in cleaned.columns}
        group_names = [names[name] for name in GROUP_HEADINGS if name in names][:3]
    if not group_names:
        raise ToolError("I can't tell what to group the sales by. Add --group "
                        f"\"Column name\". The headings are: {', '.join(cleaned.columns)}")

    symbols = currency_symbols(cleaned[amount_name])
    if len(symbols) > 1:
        raise ToolError(f"The amounts mix currencies ({' '.join(sorted(symbols))}). "
                        "Convert them to one currency first, or the totals would be wrong.")

    # Identical rows are only certain to be repeats if they share an order number.
    repeated = cleaned.duplicated()
    removed = 0
    if id_name:
        repeated &= cleaned[id_name] != ""
        removed = int(repeated.sum())
        cleaned = cleaned[~repeated]

    dates = cleaned[date_name].map(lambda text: parse_date(text, month_first))
    amounts = cleaned[amount_name].map(parse_amount)
    unreadable = dates.isna() | amounts.isna()
    skipped = cleaned[unreadable].copy()
    skipped.insert(0, "problem", [
        " and ".join(filter(None, [
            f"can't read the date '{row[date_name]}'" if bad_date else "",
            f"can't read the amount '{row[amount_name]}'" if bad_amount else ""]))
        for (_, row), bad_date, bad_amount in zip(
            skipped.iterrows(), dates[unreadable].isna(), amounts[unreadable].isna())])
    good = cleaned[~unreadable]
    if good.empty:
        raise ToolError("None of the rows has a date and an amount I can read.")

    sales = pd.DataFrame({"Date": dates[~unreadable].astype(object),
                          "Amount": amounts[~unreadable].astype(float)})
    group_labels = []
    for name in group_names:
        label = name.replace("_", " ").capitalize()
        group_labels.append(label)
        sales[label] = tidy_labels(good[name])
    # An order can cover several rows, so mark its first row and count only those.
    # A row with no order number counts as an order of its own.
    if id_name:
        numbers = good[id_name]
        sales["Counts as order"] = (~numbers.duplicated() | (numbers == "")).astype(int)
    else:
        sales["Counts as order"] = 1
    sales = sales.sort_values("Date", kind="stable").reset_index(drop=True)

    notes = []
    if removed:
        notes.append(f"Repeated rows removed: {removed}")
    elif not id_name and repeated.any():
        notes.append(f"Rows identical to another row: {int(repeated.sum())}. They were "
                     "kept, because without an order number they may be separate sales")
    if len(skipped):
        notes.append("Rows left out because the date or amount couldn't be read: "
                     f"{len(skipped)}")
        if skipped[date_name].map(lambda text: parse_date(text, not month_first)
                                  and not parse_date(text, month_first)).any():
            other = "without" if month_first else "with"
            notes.append("Some dates only make sense with the day and month the other way "
                         f"round. Check the file, then try {other} --month-first")
    refunds = int((sales["Amount"] < 0).sum())
    if refunds:
        notes.append(f"Refunds or negative amounts included in the totals: {refunds}")
    return sales, {"groups": group_labels, "notes": notes, "skipped": skipped,
                   "currency": symbols.pop() if symbols else "",
                   "count_name": "Orders" if id_name else "Sales made"}


def month_list(first, last):
    """List the first day of every month in the range, including months with no sales."""
    months = [first.replace(day=1)]
    while months[-1] < last.replace(day=1):
        month = months[-1]
        months.append(date(month.year + month.month // 12, month.month % 12 + 1, 1))
    return months


def top_groups(sales, group):
    """Return the biggest groups in order, as (label, total) pairs."""
    totals = sales.groupby(group)["Amount"].sum().sort_values(ascending=False, kind="stable")
    return list(totals.items())


def build_html(sales, facts, title, currency):
    """Fill in the web page. All the data sits inside the page, so it works offline."""
    data = {
        "currency": currency,
        "groups": facts["groups"],
        "notes": facts["notes"],
        "countName": facts["count_name"],
        "rows": [[row[0].isoformat(), round(row[1], 2), *row[2:]]
                 for row in sales.itertuples(index=False)],
    }
    # "<" is escaped so text in a client's file can't end the script early.
    packed = json.dumps(data, ensure_ascii=False).replace("<", "\\u003c")
    page = TEMPLATE.read_text(encoding="utf-8")
    return page.replace("{{TITLE}}", html.escape(title)).replace("{{DATA}}", packed)


def build_excel(path, sales, facts, title, currency):
    """Build a workbook whose totals are live formulas over the Data sheet."""
    last = len(sales) + 1
    money = f'"{currency}"#,##0;-"{currency}"#,##0' if currency else "#,##0;-#,##0"
    amounts, dates = f"Data!$B$2:$B${last}", f"Data!$A$2:$A${last}"

    with xlsxwriter.Workbook(str(path)) as book:
        font = {"font_name": "Arial"}
        sheet = book.add_worksheet("Dashboard")
        numbers = book.add_worksheet("Numbers")
        write_sheet(book, "Data", sales)
        if len(facts["skipped"]):
            write_sheet(book, "Left out", facts["skipped"])

        head = book.add_format({**font, "bold": True, "bottom": 1})
        text = book.add_format(font)
        cash = book.add_format({**font, "num_format": money})
        month_style = book.add_format({**font, "num_format": "mmm yyyy", "align": "left"})

        # Numbers sheet: one block per chart. Each formula is stored with its answer,
        # so the figures also show in previews that don't calculate.
        numbers.set_column(0, 40, 16)
        numbers.write_row(0, 0, ["Month", "Sales"], head)
        months = month_list(sales["Date"].min(), sales["Date"].max())
        by_month = sales.groupby(sales["Date"].map(lambda d: d.replace(day=1)))["Amount"].sum()
        for row, month in enumerate(months, start=1):
            numbers.write_datetime(row, 0, month, month_style)
            numbers.write_formula(
                row, 1, f'=SUMIFS({amounts},{dates},">="&A{row + 1},'
                        f'{dates},"<"&EDATE(A{row + 1},1))', cash,
                round(float(by_month.get(month, 0)), 2))
        blocks = []
        for index, group in enumerate(facts["groups"]):
            column = 3 + index * 3
            label, total = xl_col_to_name(column), xl_col_to_name(column + 1)
            source = xl_col_to_name(2 + index)
            source_range = f"Data!${source}$2:${source}${last}"
            numbers.write_row(0, column, [group, "Sales"], head)
            ranked = top_groups(sales, group)
            shown = ranked if len(ranked) <= TOP + 1 else ranked[:TOP]
            for row, (name, value) in enumerate(shown, start=1):
                numbers.write_string(row, column, name, text)
                # SUMPRODUCT, because SUMIFS treats * and ? in a name as wildcards.
                numbers.write_formula(
                    row, column + 1, f"=SUMPRODUCT(({source_range}={label}{row + 1})*{amounts})",
                    cash, round(float(value), 2))
            count = len(shown)
            if len(ranked) > count:
                rest = sum(value for _, value in ranked[count:])
                numbers.write_string(count + 1, column, "Everything else", text)
                numbers.write_formula(
                    count + 1, column + 1,
                    f"=SUM({amounts})-SUM({total}2:{total}{count + 1})", cash, round(rest, 2))
                count += 1
            blocks.append((group, column, count))

        # Dashboard sheet.
        sheet.hide_gridlines(2)
        sheet.set_column(0, 0, 2)
        sheet.set_column(1, 12, 11)
        sheet.set_row(0, 34)
        sheet.write_string(0, 1, title, book.add_format(
            {**font, "bold": True, "font_size": 20, "font_color": "#17243A", "valign": "vcenter"}))
        first, final = sales["Date"].min(), sales["Date"].max()
        sheet.write_string(1, 1, f"{first:%d %b %Y} to {final:%d %b %Y}",
                           book.add_format({**font, "font_color": "#666666"}))
        small = book.add_format({**font, "font_size": 10, "font_color": "#666666"})
        big = {**font, "bold": True, "font_size": 18, "align": "left"}
        total = float(sales["Amount"].sum())
        orders = int(sales["Counts as order"].sum())
        count_column = xl_col_to_name(len(sales.columns) - 1)
        count = f"SUM(Data!${count_column}$2:${count_column}${last})"
        cards = [("Total sales", f"=SUM({amounts})", round(total, 2), money),
                 (facts["count_name"], f"={count}", orders, "#,##0"),
                 ("Average order" if facts["count_name"] == "Orders" else "Average sale", f"=SUM({amounts})/{count}", round(total / orders, 2),
                  money.replace("#,##0", "#,##0.00"))]
        for index, (name, formula, value, style) in enumerate(cards):
            column = 1 + index * 3
            sheet.write_string(3, column, name, small)
            sheet.merge_range(4, column, 4, column + 1, "", book.add_format(big))
            sheet.write_formula(4, column, formula,
                                book.add_format({**big, "num_format": style}), value)
        sheet.set_row(4, 28)

        def add_chart(kind, name, column, count, cell, width, height):
            chart = book.add_chart({"type": kind})
            series = {"categories": ["Numbers", 1, column, count, column],
                      "values": ["Numbers", 1, column + 1, count, column + 1]}
            if kind == "line":
                series["line"] = {"color": BLUE, "width": 2.25}
                series["marker"] = {"type": "circle", "size": 6, "fill": {"color": BLUE},
                                    "border": {"color": "white"}}
            else:
                series.update(fill={"color": BLUE}, gap=60, data_labels={
                    "value": True, "num_format": money, "font": {"name": "Arial", "size": 9}})
            chart.add_series(series)
            small_font = {"name": "Arial", "size": 9, "color": "#666666"}
            chart.set_title({"name": name, "overlay": False, "layout": {"x": 0.02, "y": 0.03},
                             "name_font": {"name": "Arial", "size": 12, "color": "#191919"}})
            chart.set_legend({"none": True})
            grid = {"visible": True, "line": {"color": "#E6E6E6", "width": 0.75}}
            if kind == "line":
                chart.set_x_axis({"num_font": small_font, "num_format": "mmm yy",
                                  "text_axis": True, "line": {"color": "#BBBBBB"}})
                chart.set_y_axis({"num_font": small_font, "num_format": money,
                                  "major_gridlines": grid, "line": {"none": True}})
            else:
                chart.set_x_axis({"visible": False, "major_gridlines": {"visible": False}})
                chart.set_y_axis({"reverse": True, "num_font": small_font,
                                  "label_position": "low", "line": {"color": "#BBBBBB"},
                                  "major_gridlines": {"visible": False}})
            chart.set_chartarea({"border": {"color": "#E6E6E6"}})
            if kind == "bar":
                # Leave room for names on the left and values on the right.
                chart.set_plotarea({"layout": {"x": 0.26, "y": 0.14, "width": 0.58,
                                               "height": 0.8}})
            chart.set_size({"width": width, "height": height})
            sheet.insert_chart(cell, chart)

        add_chart("line", "Sales by month", 0, len(months), "B7", 960, 300)
        for index, (group, column, count) in enumerate(blocks):
            cell = f"{'BH'[index % 2]}{23 + index // 2 * 17}"
            add_chart("bar", f"Sales by {group.lower()}", column, count, cell,
                      960 if index % 2 == 0 and index == len(blocks) - 1 else 474, 320)
        row = 23 + (len(blocks) + 1) // 2 * 17
        for note in facts["notes"]:
            sheet.write_string(row, 1, f"Note: {note}.", small)
            row += 1
        sheet.set_landscape()
        sheet.fit_to_pages(1, 1)


def make_dashboard(df, folder, title, currency=None, **choices):
    """Create both dashboards and return a short summary to print."""
    sales, facts = prepare(df, **choices)
    if currency is None:
        currency = facts["currency"] or "£"
    folder = Path(folder)
    replace_file(folder / "dashboard.html", lambda path: path.write_text(
        build_html(sales, facts, title, currency), encoding="utf-8"))
    replace_file(folder / "dashboard.xlsx",
                 lambda path: build_excel(path, sales, facts, title, currency))
    lines = [f"Total: {currency}{sales['Amount'].sum():,.2f} from "
             f"{sales['Counts as order'].sum()} {facts['count_name'].lower()}, "
             f"{sales['Date'].min():%d %b %Y} to {sales['Date'].max():%d %b %Y}"]
    return "\n".join(lines + [f"Note: {note}." for note in facts["notes"]])


def main(arguments=None):
    parser = argparse.ArgumentParser(description="Make a dashboard from a sales file.")
    parser.add_argument("file", help="a CSV or Excel file with one sale per row")
    parser.add_argument("--title", default="Sales dashboard")
    parser.add_argument("--date", help="the date column, if it isn't found by itself")
    parser.add_argument("--amount", help="the amount column")
    parser.add_argument("--id", help="the order number column")
    parser.add_argument("--group", action="append",
                        help="a column to compare sales by. Use it up to 4 times")
    parser.add_argument("--currency", help="the symbol to show. The default is £")
    parser.add_argument("--month-first", action="store_true",
                        help="read 03/04/2026 as 4 March, the American way")
    parser.add_argument("--output", default="output/dashboard")
    options = parser.parse_args(arguments)
    try:
        if options.group and len(options.group) > 4:
            raise ToolError("Choose up to 4 groups.")
        print(make_dashboard(
            read_table(options.file), options.output, options.title, options.currency,
            date_column=options.date, amount_column=options.amount, id_column=options.id,
            groups=options.group, month_first=options.month_first))
        print(f"Saved dashboard.html and dashboard.xlsx in {options.output}")
    except (ToolError, ValueError) as error:
        print(f"Stopped: {error}")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
