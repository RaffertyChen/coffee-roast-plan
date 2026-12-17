# Coffee Roast Plan

A Python script that turns a coffee roaster's messy weekly orders into a Monday roast plan.

> Practice project: the roaster, the cafés and the orders are made up. All data is fake.

## The problem

A small roaster gets café orders in a hand-typed Excel sheet and online orders from Shopify. Every Monday the owner adds it all up by hand to decide how much coffee to roast. Typos, double entries and cancelled orders make the numbers wrong.

## What the script does

1. Reads the wholesale order sheet and the Shopify export
2. Fixes café names, coffee names, dates and amounts ("10 bags", "500g", "2 x 1kg")
3. Removes double entries, cancelled, refunded and test orders
4. Works out how much of each coffee to roast, and how many green beans that needs
5. Warns when green beans are running short
6. Saves `roast_plan.xlsx` with 4 tabs: Roast Plan, Wholesale, Online Sales, Problems Found

## Results (week of 7 to 13 Dec 2026)

- The sheet's TOTAL said ___ kg. The real wholesale orders were ___ kg.
- Coffee to roast this week: ___ kg
- Short on green beans: ___
- ___ problems found, ___ questions for the owner

<!-- Add a screenshot of the Roast Plan tab here -->

## Run it

```
pip install -r requirements.txt
python roast_plan.py --week 2026-12-07
```

`--week` takes any date in the week (Monday to Sunday). Leave it out to use the last full week.

By default the script reads `data/wholesale_orders_wk<week number>.xlsx` and `data/shopify_orders_export.csv`, and saves `roast_plan.xlsx`. To use other files:

```
python roast_plan.py --week 2026-12-14 --wholesale orders.xlsx --shopify orders_export.csv --out plan_wk51.xlsx
```

Run `python roast_plan.py --help` for every option.

## Tests

```
pytest
```

## Built with

Python, pandas, openpyxl
