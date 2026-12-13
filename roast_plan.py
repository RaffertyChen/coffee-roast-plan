import pandas as pd
import re
from openpyxl.styles import Font
from pathlib import Path

HERE = Path(__file__).parent  

df = pd.read_excel(HERE / "data" / "wholesale_orders_wk50.xlsx", header=3)
print(len(df), list(df.columns))

df.columns = ["date", "cafe", "coffee", "qty", "grind", "deliver", "notes"]
df["excel_row"] = df.index + 5

df = df.dropna(subset=["cafe"]).copy()
is_total = df["cafe"].str.strip().str.upper() == "TOTAL"
sheet_total = df.loc[is_total, "qty"].iloc[0]
df = df[~is_total].copy()
print("Real rows:", len(df), "| Sheet TOTAL says:", sheet_total)

problems = []


def add_problem(source, where, problem, action, ask_owner="No"):
    problems.append(
        {
            "Source": source,
            "Row / Order": where,
            "Problem": problem,
            "What I did": action,
            "Ask owner?": ask_owner,
        }
    )


way1 = pd.to_datetime(df["date"], format="ISO8601", errors="coerce")
way2 = pd.to_datetime(df["date"], format="mixed", dayfirst=True, errors="coerce")
df["date"] = way1.fillna(way2)
print(df["date"].dt.date.value_counts().sort_index())

in_week = (df["date"] >= "2026-12-07") & (df["date"] <= "2026-12-13")
old = df[~in_week]
for i in range(len(old)):
    row = old.iloc[i]
    add_problem(
        "Wholesale",
        f"Row {row['excel_row']}",
        f"Dated {row['date']:%d %b}, not this week",
        "Removed",
    )
print("Problems:", len(problems))
df = df[in_week].copy()
print("Rows this week:", len(df))

print(sorted(df["cafe"].str.strip().str.lower().unique()))
CAFES = CAFES = {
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
df["cafe"] = df["cafe"].str.strip().str.lower().map(CAFES)
print("Not matched:", df["cafe"].isna().sum(), "| Cafés:", df["cafe"].nunique())

customers = pd.read_csv(HERE / "data" / "customers.csv")
customers.columns = ["cafe", "suburb", "usual_day"]
new = df[~df["cafe"].isin(customers["cafe"])]
print("New cafés:", list(new["cafe"].unique()))

for cafe in new["cafe"].unique():
    rows = new.loc[new["cafe"] == cafe, "excel_row"].tolist()
    add_problem(
        "Wholesale",
        f"Rows {rows}",
        f"{cafe} is not on the customer list",
        "Counted it - please add them to the list",
        "Yes",
    )

print(sorted(df["coffee"].str.strip().str.lower().unique()))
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
key = df["coffee"].str.strip().str.lower()
unknown = df[~key.isin(COFFEES)]
for i in range(len(unknown)):
    row = unknown.iloc[i]
    add_problem(
        "Wholesale",
        f"Row {row['excel_row']}",
        f"'{row['coffee']}' is not on the product list",
        "Not counted",
        "Yes",
    )
df = df[key.isin(COFFEES)].copy()
df["coffee"] = df["coffee"].str.strip().str.lower().map(COFFEES)
print("Unknown coffees:", len(unknown), "| Rows left:", len(df))


def to_kg(qty):
    text = str(qty).strip().lower()
    found = re.search(r"\d+\.?\d*", text)
    if found is None:
        return

    number = float(found.group())
    if text.endswith("g") and not text.endswith("kg"):
        number = number / 1000
    return number


df["kg"] = df["qty"].apply(to_kg)
print(df[["excel_row", "qty", "kg"]])

for _, row in df[df["kg"].isna()].iterrows():
    add_problem(
        "Wholesale",
        f"Row {row['excel_row']}",
        f"'{row['qty']}' is not a valid quantity",
        "Not counted",
        "Yes",
    )
for _, row in df[df["qty"].astype(str).str.contains("maybe")].iterrows():
    add_problem(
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
        "Wholesale",
        f"Row {row['excel_row']}",
        f"{row['cafe']} {row['coffee']} {row['kg']} kg was cancelled",
        "Removed",
    )
df = df[~cancelled].copy()
print("Rows left:", len(df))

DAYS = {"tue": "Tuesday", "thu": "Thursday", "fri": "Friday"}
df["deliver"] = df["deliver"].str.strip().str.lower().str[:3].map(DAYS)
usual = dict(zip(customers["cafe"], customers["usual_day"]))
df["deliver"] = df["deliver"].fillna(df["cafe"].map(usual))
print(df["deliver"].value_counts())

same = ["date", "cafe", "coffee", "kg"]
for _, row in df[df.duplicated(subset=same)].iterrows():
    add_problem(
        "Wholesale",
        f"Row {row['excel_row']}",
        f"Double entry: {row['cafe']} {row['coffee']} {row['kg']} kg",
        "Counted once",
    )  
before = len(df)
df = df.drop_duplicates(subset=same)
print("Double entries removed:", before - len(df), "| Total kg:", df["kg"].sum())
add_problem(
    "Wholesale",
    "TOTAL row",
    f"Sheet TOTAL says {sheet_total} kg, real orders add up to {df['kg'].sum()} kg",
    "Ignored the TOTAL row",
)  

online = pd.read_csv(HERE / "data" / "shopify_orders_export.csv")
print(len(online), "lines,", online["Name"].nunique(), "orders")
for col in ["Financial Status", "Created at", "Tags"]:
    online[col] = online.groupby("Name")[col].transform("first")

online["date"] = pd.to_datetime(online["Created at"].str[:10])

is_paid = online["Financial Status"] == "paid"
is_test = online["Tags"].str.contains("test", na=False)
in_week = (online["date"] >= "2026-12-07") & (online["date"] <= "2026-12-13")
kept = online[is_paid & ~is_test & in_week].copy()
print("Orders kept:", kept["Name"].nunique())

orders = online.drop_duplicates("Name")
week = (orders["date"] >= "2026-12-07") & (orders["date"] <= "2026-12-13")
for _, order in orders[~week].iterrows():
    add_problem("Online", order["Name"], "Not this week", "Removed")

for _, order in orders[week].iterrows():
    if "test" in str(order["Tags"]):
        add_problem("Online", order["Name"], "Test order", "Removed")  
    elif order["Financial Status"] == "pending":
        add_problem(
            "Online",
            order["Name"],
            "Not paid yet",
            "Not counted - chase payment",
            "Yes",
        )  
    elif order["Financial Status"] != "paid":
        add_problem("Online", order["Name"], "Refunded or voided", "Removed")

name = kept["Lineitem name"]
kept["coffee"] = name.str.split(" - ").str[0].str.strip().str.lower().map(COFFEES)
print(list(kept.loc[kept["coffee"].isna(), "Lineitem name"].unique()))


def bag_kg(text):
    if "250g" in text:
        return 0.25
    if "1kg" in text:
        return 1.0
    return 0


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

products = pd.read_csv(HERE / "data" / "products.csv")
products.columns = ["coffee", "type", "price", "loss", "stock"]
plan = products[["coffee", "loss", "stock"]].copy()
plan["wholesale_kg"] = plan["coffee"].map(df.groupby("coffee")["kg"].sum()).fillna(0)
plan["online_kg"] = plan["coffee"].map(kept.groupby("coffee")["kg"].sum()).fillna(0)
plan["roast_kg"] = plan["wholesale_kg"] + plan["online_kg"]
plan["green_needed"] = (plan["roast_kg"] / (1 - plan["loss"] / 100)).round(1)
spare = plan["stock"] - plan["green_needed"]


def status(spare):
    if spare < 0:
        return f"SHORT by {-spare:.1f} kg - order more!"
    return "OK"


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
wholesale.columns = [
    "Delivery day",
    "Cafe",
    "Coffee",
    "Kg",
    "Value",
] 

with pd.ExcelWriter(HERE / "roast_plan.xlsx", engine="openpyxl") as writer:
    plan.to_excel(writer, sheet_name="Roast Plan", index=False)
    wholesale.to_excel(writer, sheet_name="Wholesale", index=False)
    summary.to_excel(writer, sheet_name="Online Sales", index=False)
    pd.DataFrame(problems).to_excel(writer, sheet_name="Problems Found", index=False)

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

print(plan.to_string())
print(summary)
print("Problems:", len(problems))
