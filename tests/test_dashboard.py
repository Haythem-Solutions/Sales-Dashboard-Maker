import json
import re
from datetime import date

import openpyxl
import pandas as pd
import pytest

import dashboard
from table_io import ToolError, parse_amount, parse_date, read_table


def table(rows, columns=("Order ID", "Date", "Category", "Total")):
    return pd.DataFrame(rows, columns=columns, dtype=str)


@pytest.mark.parametrize("text, expected", [
    ("1,234.50", 1234.5), ("£45", 45), ("-12", -12), ("(12.00)", -12), (".5", 0.5),
    ("", None), ("TBC", None), ("1.234,50", None), ("1,23", None), ("-", None)])
def test_amounts(text, expected):
    assert parse_amount(text) == expected


@pytest.mark.parametrize("text, expected", [
    ("03/04/2026", date(2026, 4, 3)), ("2026-04-03 00:00:00", date(2026, 4, 3)),
    ("3 Apr 2026", date(2026, 4, 3)), ("03.04.26", date(2026, 4, 3)),
    ("31/02/2026", None), ("04/13/2026", None), ("", None)])
def test_dates(text, expected):
    assert parse_date(text) == expected


def test_month_first_dates():
    assert parse_date("03/04/2026", month_first=True) == date(2026, 3, 4)


def test_repeats_need_an_order_number():
    row = ["1", "01/01/2026", "Tea", "5"]
    sales, _ = dashboard.prepare(table([row, row]))
    assert len(sales) == 1
    sales, facts = dashboard.prepare(table([row, row]).drop(columns="Order ID"))
    assert len(sales) == 2 and "identical" in facts["notes"][0]


def test_order_with_two_items_counts_once():
    sales, _ = dashboard.prepare(table([
        ["1", "01/01/2026", "Tea", "5"], ["1", "01/01/2026", "Cake", "3"],
        ["", "02/01/2026", "Tea", "5"], ["", "02/01/2026", "Cake", "5"]]))
    assert sales["Counts as order"].sum() == 3 and sales["Amount"].sum() == 18


def test_unreadable_rows_are_set_aside_not_guessed():
    sales, facts = dashboard.prepare(table([
        ["1", "01/01/2026", "Tea", "5"], ["2", "soon", "Tea", "5"], ["3", "01/01/2026", "Tea", "?"]]))
    assert len(sales) == 1
    assert list(facts["skipped"]["order_id"]) == ["2", "3"]


def test_american_dates_give_a_warning():
    _, facts = dashboard.prepare(table([
        ["1", "01/02/2026", "Tea", "5"], ["2", "01/25/2026", "Tea", "5"]]))
    assert any("--month-first" in note for note in facts["notes"])


def test_spelling_of_groups_is_joined():
    sales, _ = dashboard.prepare(table([
        ["1", "01/01/2026", "Tea", "5"], ["2", "01/01/2026", " tea", "5"],
        ["3", "01/01/2026", "Tea", "5"], ["4", "01/01/2026", "", "5"]]))
    assert dict(dashboard.top_groups(sales, "Category")) == {"Tea": 15, "Not given": 5}


def test_mixed_currencies_are_refused():
    with pytest.raises(ToolError, match="currencies"):
        dashboard.prepare(table([["1", "01/01/2026", "Tea", "£5"], ["2", "01/01/2026", "Tea", "$5"]]))


def test_unknown_headings_explain_what_to_do():
    with pytest.raises(ToolError, match="--amount"):
        dashboard.prepare(table([["1", "01/01/2026", "Tea", "5"]], ["a", "Date", "Category", "b"]))


def test_empty_months_are_shown():
    assert len(dashboard.month_list(date(2025, 11, 5), date(2026, 2, 1))) == 4


def test_both_dashboards_hold_the_right_numbers(tmp_path):
    rows = [[str(i), f"{i % 28 + 1:02}/0{i % 3 + 1}/2026", f"Type {i % 12}", str(i)]
            for i in range(1, 61)]
    rows.append(["99", "01/01/2026", "</script><b>=1+1", "10"])
    source = tmp_path / "in.xlsx"
    table(rows).to_excel(source, index=False)
    dashboard.make_dashboard(read_table(source), tmp_path, "A & B")

    page = (tmp_path / "dashboard.html").read_text(encoding="utf-8")
    assert "<title>A &amp; B</title>" in page and page.count("</script>") == 2
    packed = re.search(r'id="data">(.*?)</script>', page, re.S).group(1)
    assert sum(row[1] for row in json.loads(packed)["rows"]) == 1840

    book = openpyxl.load_workbook(tmp_path / "dashboard.xlsx", data_only=True)
    assert book["Dashboard"]["B5"].value == 1840
    numbers = book["Numbers"]
    assert sum(numbers.cell(row, 2).value for row in range(2, 5)) == 1840
    assert numbers.cell(10, 4).value == "Everything else"
    assert sum(numbers.cell(row, 5).value for row in range(2, 11)) == 1840


def test_missing_file_is_explained(capsys):
    assert dashboard.main(["nope.csv"]) == 1
    assert "Could not find" in capsys.readouterr().out
