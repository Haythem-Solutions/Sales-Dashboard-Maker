"""Shared helpers: open CSV or Excel files, read dates and money, save Excel."""

import os
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

FILE_TYPES = (".csv", ".xlsx", ".xlsm")


class ToolError(Exception):
    """A problem the user can fix. The message is shown without a traceback."""


def read_table(path):
    """Open a CSV or Excel file with every cell kept as text."""
    path = Path(path)
    if not path.is_file():
        raise ToolError(f"Could not find the file {path}")
    kind = path.suffix.lower()
    if kind not in FILE_TYPES:
        raise ToolError(f"{path.name} is not a CSV or Excel (.xlsx) file")

    options = {"dtype": str, "keep_default_na": False}
    try:
        if kind == ".csv":
            try:
                df = pd.read_csv(path, encoding="utf-8-sig", **options)
            except UnicodeDecodeError:
                # Older versions of Excel on Windows save CSV files this way.
                df = pd.read_csv(path, encoding="cp1252", **options)
        else:
            with pd.ExcelFile(path) as book:
                if len(book.sheet_names) > 1:
                    print(
                        f"Note: {path.name} has {len(book.sheet_names)} sheets. "
                        f"Only the first, '{book.sheet_names[0]}', was read."
                    )
                df = book.parse(book.sheet_names[0], **options)
    except PermissionError:
        raise ToolError(f"{path.name} is open in another program. Close it first.")
    except Exception as error:
        raise ToolError(f"{path.name} could not be read: {error}")

    if df.empty:
        raise ToolError(f"{path.name} has no rows of data")
    df = df.fillna("").astype(str)
    df.columns = [str(name) for name in df.columns]
    # Excel sheets often end with rows that look used but are blank.
    not_blank = df.apply(lambda column: column.str.strip() != "").any(axis=1)
    return df[not_blank].reset_index(drop=True)


def clean_column_name(name):
    """Turn a heading like ' Order Date ' into 'order_date'."""
    return "_".join(name.strip().lower().split())


def simplify(name):
    """Turn 'E-mail Address' into 'emailaddress' so headings can be compared."""
    return re.sub(r"[^a-z0-9]", "", str(name).lower())


def parse_date(text, month_first=False):
    """Return a date, or None if the text isn't clearly a date.

    03/04/2026 is 3 April unless month_first is True.
    """
    text = str(text).strip()
    iso = re.fullmatch(r"(\d{4}-\d{2}-\d{2})(?:[T ][\d:.]+Z?)?", text)
    if iso:
        text = iso.group(1)
    slashed = re.sub(r"[.\-]", "/", text)
    order = "%m/%d" if month_first else "%d/%m"
    attempts = [
        (text, "%Y-%m-%d"),
        (slashed, f"{order}/%Y"),
        (slashed, f"{order}/%y"),
        (text, "%d %b %Y"),
        (text, "%d %B %Y"),
        (text, "%d-%b-%Y"),
        (text, "%d-%b-%y"),
    ]
    for value, pattern in attempts:
        try:
            return datetime.strptime(value, pattern).date()
        except ValueError:
            continue
    return None


def parse_amount(text):
    """Return a number, or None if the text isn't clearly an amount.

    Understands 1,234.50, £45, -12 and (12.00) for a negative. It refuses
    1.234,50, because guessing wrong would change a total a hundredfold.
    """
    text = re.sub(r"[£$€\s]", "", str(text))
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1]
    if not re.fullmatch(r"-?(\d{1,3}(,\d{3})+|\d+)?(\.\d+)?", text):
        return None
    if not re.search(r"\d", text):
        return None
    number = float(text.replace(",", ""))
    return -number if negative else number


def currency_symbols(values):
    """Return the set of currency symbols used in a column."""
    return {symbol for value in values for symbol in "£$€" if symbol in str(value)}


def write_sheet(book, name, df):
    """Add a table to an xlsxwriter workbook, with a styled heading row.

    Text is always written as text, so a cell such as '=1+1' from a client's
    file can never run as a formula, and phone numbers keep their first zero.
    """
    heading = book.add_format(
        {"bold": True, "font_name": "Arial", "font_color": "white",
         "bg_color": "#17243A", "valign": "vcenter"}
    )
    body = book.add_format({"font_name": "Arial", "font_size": 10})
    dates = book.add_format(
        {"font_name": "Arial", "font_size": 10, "num_format": "dd/mm/yyyy"}
    )
    money = book.add_format(
        {"font_name": "Arial", "font_size": 10, "num_format": "#,##0.00"}
    )

    sheet = book.add_worksheet(name)
    sheet.set_row(0, 22)
    for column, title in enumerate(df.columns):
        sheet.write_string(0, column, str(title), heading)
        widest = max([len(str(title))] + [len(str(v)) for v in df.iloc[:200, column]])
        sheet.set_column(column, column, min(widest + 3, 45))
    for row, values in enumerate(df.itertuples(index=False), start=1):
        for column, value in enumerate(values):
            if isinstance(value, date):
                sheet.write_datetime(row, column, value, dates)
            elif isinstance(value, float):
                sheet.write_number(row, column, value, money)
            elif isinstance(value, int):
                sheet.write_number(row, column, value, body)
            else:
                sheet.write_string(row, column, str(value), body)
    sheet.freeze_panes(1, 0)
    if len(df):
        sheet.autofilter(0, 0, len(df), len(df.columns) - 1)
    return sheet


def replace_file(path, save):
    """Write to a temporary file, then swap it in, so a crash can't leave half a file.

    `save` is a function that is given the temporary path to write to.
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f"~{path.name}")
    save(temporary)
    try:
        os.replace(temporary, path)
    except PermissionError:
        temporary.unlink()
        raise ToolError(f"{path.name} is open in another program. Close it and run again.")
