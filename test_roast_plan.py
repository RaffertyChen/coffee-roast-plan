"""Tests for roast_plan.py. Run them with: pytest"""

from datetime import date

import pandas as pd
import pytest
from openpyxl import load_workbook

from roast_plan import (
    DATA,
    bag_kg,
    last_full_week,
    main,
    make_roast_plan,
    status,
    to_kg,
    week_dates,
)

SAMPLE_WEEK = date(2026, 12, 7)


def run_week(monday, wholesale_file=DATA / "wholesale_orders_wk50.xlsx"):
    return make_roast_plan(
        monday,
        wholesale_file,
        DATA / "shopify_orders_export.csv",
        DATA / "products.csv",
        DATA / "customers.csv",
    )


# Amounts


@pytest.mark.parametrize(
    "qty, kg",
    [
        (12, 12),
        ("4kg", 4),
        ("1.5 kg", 1.5),
        ("10 bags", 10),
        ("500g", 0.5),
        ("500 g", 0.5),
        ("2 x 1kg", 2),
        ("2 x 500g", 1),
        ("2x500g", 1),
        ("3 × 250g", 0.75),
        ("8 (maybe 10)", 8),
    ],
)
def test_to_kg(qty, kg):
    assert to_kg(qty) == pytest.approx(kg)


@pytest.mark.parametrize("qty", ["TBC", "", float("nan"), None])
def test_to_kg_without_a_number_is_none(qty):
    assert to_kg(qty) is None


def test_bag_kg():
    assert bag_kg("House Blend - 250g / Filter") == 0.25
    assert bag_kg("Night Owl Espresso - 1kg / Whole Bean") == 1.0
    assert bag_kg("KeepCup Brew 12oz") == 0


def test_status():
    assert status(3.0) == "OK"
    assert status(0) == "OK"
    assert status(-7.4) == "SHORT by 7.4 kg - order more!"


# Week dates


@pytest.mark.parametrize("day", [date(2026, 12, 7), date(2026, 12, 10), date(2026, 12, 13)])
def test_week_dates_runs_monday_to_sunday(day):
    assert week_dates(day) == (date(2026, 12, 7), date(2026, 12, 13))


def test_last_full_week():
    # run on Monday 14 Dec: last week is 7 to 13 Dec
    assert last_full_week(date(2026, 12, 14)) == (date(2026, 12, 7), date(2026, 12, 13))
    # run on Sunday 13 Dec: that week isn't over yet, so use the one before
    assert last_full_week(date(2026, 12, 13)) == (date(2026, 11, 30), date(2026, 12, 6))


# Whole report


def test_sample_week_numbers():
    report = run_week(SAMPLE_WEEK)
    plan = report["Roast Plan"].set_index("Coffee")
    problems = report["Problems Found"]

    assert report["Wholesale"]["Kg"].sum() == 110.5
    assert plan["Online (kg)"].sum() == 50.75
    assert plan["Roast this week (kg)"].sum() == 161.25
    assert plan.loc["Ethiopia Yirgacheffe", "Status"] == "SHORT by 7.4 kg - order more!"
    assert (plan["Status"] == "OK").sum() == 5
    assert len(problems) == 20
    assert (problems["Ask owner?"] == "Yes").sum() == 7


def test_blank_quantity_is_described_in_plain_words():
    problems = run_week(SAMPLE_WEEK)["Problems Found"].set_index("Row / Order")

    # row 8 has an empty Qty cell, row 39 says "TBC"
    assert problems.loc["Row 8", "Problem"] == "Quantity is blank"
    assert problems.loc["Row 39", "Problem"] == "'TBC' is not a valid quantity"
    assert not problems["Problem"].str.contains("nan").any()


def test_another_week_only_counts_that_weeks_orders():
    report = run_week(date(2026, 11, 30))
    plan = report["Roast Plan"].set_index("Coffee")

    # the one café order dated 30 Nov, and the one paid Shopify order on 6 Dec
    assert report["Wholesale"]["Kg"].sum() == 5
    assert plan.loc["House Blend", "Wholesale (kg)"] == 5
    assert plan["Online (kg)"].sum() == 0.75


def test_sheet_without_total_notes_or_delivery_days(tmp_path):
    # a quiet week: no TOTAL row, and the Deliver and Notes columns are empty
    sheet = pd.DataFrame(
        [
            ["2026-12-15", "Blue Tram", "HB", "2 x 500g", "Espresso", None, None],
            ["16/12/2026", "Seaside Deli", "Brazil", "2 x 1kg", "Filter", None, None],
        ],
        columns=["Order Date ", " Café", "Coffee", "Qty (kg) ", "Grind", "Deliver", "Notes"],
    )
    path = tmp_path / "wholesale_orders_wk51.xlsx"
    sheet.to_excel(path, startrow=3, index=False)

    report = run_week(date(2026, 12, 14), path)
    wholesale = report["Wholesale"].set_index("Cafe")
    problems = report["Problems Found"]

    assert wholesale.loc["Blue Tram Espresso", "Kg"] == 1.0
    assert wholesale.loc["Blue Tram Espresso", "Delivery day"] == "Friday"
    assert wholesale.loc["Seaside Deli", "Kg"] == 2.0
    assert "Seaside Deli is not on the customer list" in problems["Problem"].tolist()
    assert not problems["Row / Order"].eq("TOTAL row").any()


# Command line


def test_command_line_saves_the_report(tmp_path, capsys):
    out = tmp_path / "plan.xlsx"
    main(["--week", "2026-12-09", "--out", str(out)])

    assert load_workbook(out).sheetnames == [
        "Roast Plan",
        "Wholesale",
        "Online Sales",
        "Problems Found",
    ]
    printed = capsys.readouterr().out
    assert "Mon 07 Dec 2026 to Sun 13 Dec 2026" in printed
    assert "Roast this week: 161.25 kg" in printed


def test_command_line_stops_when_a_file_is_missing(tmp_path):
    # there is no wholesale_orders_wk51.xlsx in data/
    with pytest.raises(SystemExit):
        main(["--week", "2026-12-14", "--out", str(tmp_path / "plan.xlsx")])
