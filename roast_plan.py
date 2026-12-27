"""Turn a roaster's weekly order sheet and Shopify export into a Monday roast plan.

    python roast_plan.py                     # last full week (Monday to Sunday)
    python roast_plan.py --week 2026-12-07   # the week that has 7 Dec 2026 in it

Run `python roast_plan.py --help` to pick other input or output files.
"""

import argparse
import re
from datetime import date, timedelta
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font

HERE = Path(__file__).parent
DATA = HERE / "data"

CAFES = {
    "the corner spoon": "The Corner Spoon",
    "corner spoon": "The Corner Spoon",
    "blue tram": "Blue Tram Espresso",
    "blue tram espresso": "Blue Tram Espresso",
    "driftline": "Driftline Kitchen",
    "driftline kitchen": "Driftline Kitchen",
    "kettlebird": "Kettlebird Café",
    "kettlebird cafe": "Kettlebird Café",
    "kettlebird café": "Kettlebird Café",
    "l12": "Laneway Twelve",
    "laneway 12": "Laneway Twelve",
    "laneway twelve": "Laneway Twelve",
    "milk & moss": "Milk & Moss",
    "milk and moss": "Milk & Moss",
    "moth & marigold": "Moth & Marigold",
    "moth and marigold": "Moth & Marigold",
    "platform nine": "Platform Nine",
}

COFFEES = {
    "house blend": "House Blend",
    "hb": "House Blend",
    "house": "House Blend",
    "night owl": "Night Owl Espresso",
    "no": "Night Owl Espresso",
    "ethiopia": "Ethiopia Yirgacheffe",
    "yirg": "Ethiopia Yirgacheffe",
    "colombia huila": "Colombia Huila",
    "columbia": "Colombia Huila",
    "huila": "Colombia Huila",
    "brazil": "Brazil Cerrado",
    "cerrado": "Brazil Cerrado",
    "decaf": "Swiss Water Decaf",
    "deco": "Swiss Water Decaf",
    "swd": "Swiss Water Decaf",
    "night owl espresso": "Night Owl Espresso",
    "ethiopia yirgacheffe": "Ethiopia Yirgacheffe",
    "brazil cerrado": "Brazil Cerrado",
    "swiss water decaf": "Swiss Water Decaf",
    "columbia huila": "Colombia Huila",
}

DAYS = {"tue": "Tuesday", "thu": "Thursday", "fri": "Friday"}

PROBLEM_COLUMNS = ["Source", "Row / Order", "Problem", "What I did", "Ask owner?"]


def week_dates(day):
    """Monday and Sunday of the week that has `day` in it."""
    monday = day - timedelta(days=day.weekday())
    return monday, monday + timedelta(days=6)


def last_full_week(today=None):
    """Monday and Sunday of the last week that has finished."""
    today = today or date.today()
    return week_dates(today - timedelta(days=7))


def in_week(dates, monday):
    """True for each date from Monday to Sunday of that week."""
    start = pd.Timestamp(monday)
    end = pd.Timestamp(monday + timedelta(days=7))
    return (dates >= start) & (dates < end)


def to_kg(qty):
    """Turn an amount like 12, '4kg', '500g', '10 bags' or '2 x 500g' into kg.

    Wholesale bags are 1 kg, so '10 bags' = 10. Returns None if there is no number.
    """
    text = str(qty).strip().lower()
    pack = re.search(r"(\d+\.?\d*)\s*[x×*]\s*(\d+\.?\d*)", text)
    first = re.search(r"\d+\.?\d*", text)
    if pack:
        # "2 x 500g" or "2 x 1kg" = 2 bags of that size
        number = float(pack.group(1)) * float(pack.group(2))
    elif first:
        number = float(first.group())
    else:
        return None

    # a number written right before "g" (not "kg") is grams
    if re.search(r"\d\s*g(rams?)?\b", text):
        number = number / 1000
    return number


def bag_kg(text):
    if "250g" in text:
        return 0.25
    if "1kg" in text:
        return 1.0
    return 0


def status(spare):
    if spare < 0:
        return f"SHORT by {-spare:.1f} kg - order more!"
    return "OK"


def add_problem(problems, source, where, problem, action, ask_owner="No"):
    problems.append(dict(zip(PROBLEM_COLUMNS, [source, where, problem, action, ask_owner])))


def clean_wholesale(path, monday, customers, problems):
    """Read the café order sheet and keep the real orders for the week."""
    df = pd.read_excel(path, header=3)
    df.columns = ["date", "cafe", "coffee", "qty", "grind", "deliver", "notes"]
    df["excel_row"] = df.index + 5
    # a column that is blank all week gets read as numbers, so make these text
    text = ["cafe", "coffee", "deliver", "notes"]
    df[text] = df[text].astype("string")

    df = df.dropna(subset=["cafe"]).copy()
    is_total = df["cafe"].str.strip().str.upper() == "TOTAL"
    sheet_total = df.loc[is_total, "qty"].iloc[0] if is_total.any() else None
    df = df[~is_total].copy()

    way1 = pd.to_datetime(df["date"], format="ISO8601", errors="coerce")
    way2 = pd.to_datetime(df["date"], format="mixed", dayfirst=True, errors="coerce")
    df["date"] = way1.fillna(way2)

    this_week = in_week(df["date"], monday)
    for _, row in df[~this_week].iterrows():
        where = f"Row {row['excel_row']}"
        if pd.isna(row["date"]):
            add_problem(problems, "Wholesale", where, "Date not readable", "Not counted", "Yes")
        else:
            add_problem(
                problems,
                "Wholesale",
                where,
                f"Dated {row['date']:%d %b}, not this week",
                "Removed",
            )
    df = df[this_week].copy()

    # a spelling we don't know keeps its own name, so it shows up as a new café
    name = df["cafe"].str.strip()
    df["cafe"] = name.str.lower().map(CAFES).fillna(name)

    new = df[~df["cafe"].isin(customers["cafe"])]
    for cafe in new["cafe"].unique():
        rows = new.loc[new["cafe"] == cafe, "excel_row"].tolist()
        add_problem(
            problems,
            "Wholesale",
            f"Rows {rows}",
            f"{cafe} is not on the customer list",
            "Counted it - please add them to the list",
            "Yes",
        )

    key = df["coffee"].str.strip().str.lower()
    for _, row in df[~key.isin(COFFEES)].iterrows():
        add_problem(
            problems,
            "Wholesale",
            f"Row {row['excel_row']}",
            f"'{row['coffee']}' is not on the product list",
            "Not counted",
            "Yes",
        )
    df = df[key.isin(COFFEES)].copy()
    df["coffee"] = df["coffee"].str.strip().str.lower().map(COFFEES)

    df["kg"] = df["qty"].apply(to_kg)
    for _, row in df[df["kg"].isna()].iterrows():
        # an empty cell is read as "nan", which means nothing to the owner
        blank = pd.isna(row["qty"]) or str(row["qty"]).strip() == ""
        add_problem(
            problems,
            "Wholesale",
            f"Row {row['excel_row']}",
            "Quantity is blank" if blank else f"'{row['qty']}' is not a valid quantity",
            "Not counted",
            "Yes",
        )
    for _, row in df[df["qty"].astype(str).str.contains("maybe")].iterrows():
        add_problem(
            problems,
            "Wholesale",
            f"Row {row['excel_row']}",
            f"'{row['qty']}' contains multiple values",
            "Counted first value",
            "Yes",
        )
    df = df[df["kg"].notna()].copy()

    cancelled = df["notes"].str.lower().str.contains("cancel", na=False)
    for _, row in df[cancelled].iterrows():
        add_problem(
            problems,
            "Wholesale",
            f"Row {row['excel_row']}",
            f"{row['cafe']} {row['coffee']} {row['kg']} kg was cancelled",
            "Removed",
        )
    df = df[~cancelled].copy()

    df["deliver"] = df["deliver"].str.strip().str.lower().str[:3].map(DAYS)
    usual = dict(zip(customers["cafe"], customers["usual_day"]))
    df["deliver"] = df["deliver"].fillna(df["cafe"].map(usual))

    same = ["date", "cafe", "coffee", "kg"]
    for _, row in df[df.duplicated(subset=same)].iterrows():
        add_problem(
            problems,
            "Wholesale",
            f"Row {row['excel_row']}",
            f"Double entry: {row['cafe']} {row['coffee']} {row['kg']} kg",
            "Counted once",
        )
    df = df.drop_duplicates(subset=same)

    if sheet_total is not None:
        add_problem(
            problems,
            "Wholesale",
            "TOTAL row",
            f"Sheet TOTAL says {sheet_total} kg, real orders add up to {df['kg'].sum()} kg",
            "Ignored the TOTAL row",
        )
    return df


def clean_online(path, monday, problems):
    """Read the Shopify export. Returns the paid coffee lines and a sales summary."""
    online = pd.read_csv(path)
    for col in ["Financial Status", "Created at", "Tags"]:
        online[col] = online.groupby("Name")[col].transform("first")
    online["Tags"] = online["Tags"].fillna("")

    # the first 10 letters are the shop's own (Sydney) date
    online["date"] = pd.to_datetime(online["Created at"].str[:10])

    is_paid = online["Financial Status"] == "paid"
    is_test = online["Tags"].str.contains("test", na=False)
    this_week = in_week(online["date"], monday)
    kept = online[is_paid & ~is_test & this_week].copy()

    orders = online.drop_duplicates("Name")
    week = in_week(orders["date"], monday)
    for _, order in orders[~week].iterrows():
        add_problem(problems, "Online", order["Name"], "Not this week", "Removed")

    for _, order in orders[week].iterrows():
        if "test" in str(order["Tags"]):
            add_problem(problems, "Online", order["Name"], "Test order", "Removed")
        elif order["Financial Status"] == "pending":
            add_problem(
                problems,
                "Online",
                order["Name"],
                "Not paid yet",
                "Not counted - chase payment",
                "Yes",
            )
        elif order["Financial Status"] != "paid":
            add_problem(problems, "Online", order["Name"], "Refunded or voided", "Removed")

    name = kept["Lineitem name"]
    kept["coffee"] = name.str.split(" - ").str[0].str.strip().str.lower().map(COFFEES)
    kept["kg"] = name.apply(bag_kg) * kept["Lineitem quantity"]
    kept["sales"] = kept["Lineitem price"] * kept["Lineitem quantity"]
    is_coffee = kept["coffee"].notna()
    is_gift = kept["Lineitem sku"].str.startswith("GC")
    is_sub = kept["Tags"].str.contains("Subscription", na=False)
    summary = pd.DataFrame(
        {
            "What": [
                "Paid orders",
                "Coffee sold (kg)",
                "Coffee sales (AUD)",
                "Merch sales (AUD)",
                "Gift cards sold (AUD)",
                "Subscription coffee (kg)",
                "Discounts given (AUD)",
                "Orders waiting for payment",
            ],
            "Amount": [
                kept["Name"].nunique(),
                kept["kg"].sum(),
                kept.loc[is_coffee, "sales"].sum(),
                kept.loc[~is_coffee & ~is_gift, "sales"].sum(),
                kept.loc[is_gift, "sales"].sum(),
                kept.loc[is_sub, "kg"].sum(),
                kept["Discount Amount"].sum(),
                (orders[week]["Financial Status"] == "pending").sum(),
            ],
        }
    )
    return kept, summary


def make_roast_plan(monday, wholesale_file, shopify_file, products_file, customers_file):
    """Do the whole job for one week. Returns the 4 report tabs as tables."""
    problems = []

    customers = pd.read_csv(customers_file)
    customers.columns = ["cafe", "suburb", "usual_day"]
    products = pd.read_csv(products_file)
    products.columns = ["coffee", "type", "price", "loss", "stock"]

    df = clean_wholesale(wholesale_file, monday, customers, problems)
    kept, summary = clean_online(shopify_file, monday, problems)

    plan = products[["coffee", "loss", "stock"]].copy()
    plan["wholesale_kg"] = plan["coffee"].map(df.groupby("coffee")["kg"].sum()).fillna(0)
    plan["online_kg"] = plan["coffee"].map(kept.groupby("coffee")["kg"].sum()).fillna(0)
    plan["roast_kg"] = plan["wholesale_kg"] + plan["online_kg"]
    plan["green_needed"] = (plan["roast_kg"] / (1 - plan["loss"] / 100)).round(1)
    spare = plan["stock"] - plan["green_needed"]
    plan["status"] = spare.apply(status)

    price = dict(zip(products["coffee"], products["price"]))
    df["value"] = df["kg"] * df["coffee"].map(price)

    plan = plan[
        [
            "coffee",
            "wholesale_kg",
            "online_kg",
            "roast_kg",
            "loss",
            "green_needed",
            "stock",
            "status",
        ]
    ]
    plan.columns = [
        "Coffee",
        "Wholesale (kg)",
        "Online (kg)",
        "Roast this week (kg)",
        "Roast loss %",
        "Green beans needed (kg)",
        "Green beans in stock (kg)",
        "Status",
    ]
    wholesale = df[["deliver", "cafe", "coffee", "kg", "value"]]
    wholesale.columns = ["Delivery day", "Cafe", "Coffee", "Kg", "Value"]

    return {
        "Roast Plan": plan,
        "Wholesale": wholesale,
        "Online Sales": summary,
        "Problems Found": pd.DataFrame(problems, columns=PROBLEM_COLUMNS),
    }


def save_report(report, path):
    """Save the 4 tabs to Excel with bold headers, wide columns and $ amounts."""
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, table in report.items():
            table.to_excel(writer, sheet_name=sheet_name, index=False)

        for ws in writer.sheets.values():
            for cell in ws[1]:
                cell.font = Font(bold=True)
            for col in ws.columns:
                longest = max(len(str(cell.value)) for cell in col)
                ws.column_dimensions[col[0].column_letter].width = longest + 2

        for cell in writer.sheets["Wholesale"]["E"][1:]:
            cell.number_format = "$#,##0.00"

        for row in writer.sheets["Online Sales"].iter_rows(min_row=2):
            if "AUD" in row[0].value:
                row[1].number_format = "$#,##0.00"

        for cell in writer.sheets["Roast Plan"]["H"][1:]:
            if cell.value.startswith("SHORT"):
                cell.font = Font(bold=True, color="C00000")


def main(args=None):
    parser = argparse.ArgumentParser(description="Make the Monday roast plan for one week.")
    parser.add_argument(
        "--week",
        type=date.fromisoformat,
        help="any date in the week, like 2026-12-07 (default: last full week)",
    )
    parser.add_argument(
        "--wholesale",
        type=Path,
        help="café order sheet (default: data/wholesale_orders_wk<week number>.xlsx)",
    )
    parser.add_argument(
        "--shopify",
        type=Path,
        default=DATA / "shopify_orders_export.csv",
        help="Shopify order export (default: data/shopify_orders_export.csv)",
    )
    parser.add_argument(
        "--products",
        type=Path,
        default=DATA / "products.csv",
        help="coffees, prices, roast loss and stock (default: data/products.csv)",
    )
    parser.add_argument(
        "--customers",
        type=Path,
        default=DATA / "customers.csv",
        help="cafés and their usual delivery day (default: data/customers.csv)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=HERE / "roast_plan.xlsx",
        help="where to save the report (default: roast_plan.xlsx)",
    )
    args = parser.parse_args(args)

    monday, sunday = week_dates(args.week) if args.week else last_full_week()
    week_number = monday.isocalendar().week
    wholesale_file = args.wholesale or DATA / f"wholesale_orders_wk{week_number:02d}.xlsx"
    for path in [wholesale_file, args.shopify, args.products, args.customers]:
        if not path.exists():
            parser.error(f"can't find {path}")

    report = make_roast_plan(monday, wholesale_file, args.shopify, args.products, args.customers)
    save_report(report, args.out)

    plan = report["Roast Plan"]
    problems = report["Problems Found"]
    print(f"Week {week_number}: {monday:%a %d %b %Y} to {sunday:%a %d %b %Y}")
    print(
        f"Roast this week: {plan['Roast this week (kg)'].sum()} kg "
        f"(wholesale {plan['Wholesale (kg)'].sum()} kg + online {plan['Online (kg)'].sum()} kg)"
    )
    for _, row in plan[plan["Status"] != "OK"].iterrows():
        print(f"{row['Coffee']}: {row['Status']}")
    asks = (problems["Ask owner?"] == "Yes").sum()
    print(f"Problems found: {len(problems)} ({asks} to ask the owner)")
    print(f"Saved {args.out}")


if __name__ == "__main__":
    main()
