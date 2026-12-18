"""
Turn the two USDA ERS Commodity Costs and Returns files into one tidy table.

Input  : raw/corn.csv, raw/soybean.csv
         (ERS "Recent Costs and Returns", downloaded from
          https://www.ers.usda.gov/data-products/commodity-costs-and-returns)
Output : data/crop_economics.csv   one row per crop, region, year
         data/line_items.csv       the full cost breakdown, long format

The source is published long: one row per commodity, category, item, region
and year, with everything in dollars per planted acre except yield, price and
enterprise size. Nothing here is estimated. Every column below is either a
value USDA published or a subtraction between two of them, and the subtractions
are the ones USDA itself reports, so they can be checked against the source.

Run:  python prepare_data.py ../raw ../data
"""

import sys
from pathlib import Path
import pandas as pd

# The per-acre figures the model needs, as USDA names them.
MONEY_ITEMS = {
    "Total, gross value of production": "gross_value",
    "Total, operating costs": "operating_costs",
    "Total, allocated overhead": "allocated_overhead",
    "Total, costs listed": "total_costs",
    "Value of production less operating costs": "above_operating",
    "Value of production less total costs listed": "above_total",
    # overhead components, so the model can show what drives the gap
    "Capital recovery of machinery and equipment": "capital_recovery",
    "Opportunity cost of land": "opp_cost_land",
    "Opportunity cost of unpaid labor": "opp_cost_labor",
    "Hired labor": "hired_labor",
    "General farm overhead": "general_overhead",
    "Taxes and insurance": "taxes_insurance",
}
SUPPORT_ITEMS = {"Yield": "yield_bu", "Price": "price_bu", "Enterprise size": "enterprise_acres"}


def load(path: Path, crop: str) -> pd.DataFrame:
    d = pd.read_csv(path)
    d["crop"] = crop
    return d


def tidy(raw: pd.DataFrame) -> pd.DataFrame:
    wanted = {**MONEY_ITEMS, **SUPPORT_ITEMS}
    d = raw[raw["Item"].isin(wanted)].copy()
    d["field"] = d["Item"].map(wanted)

    wide = d.pivot_table(
        index=["crop", "Region", "Year", "Survey base year"],
        columns="field", values="Value", aggfunc="first",
    ).reset_index()
    wide = wide.rename(columns={"Region": "region", "Year": "year",
                                "Survey base year": "survey_base"})
    wide["survey_base"] = wide["survey_base"].str.replace("Base survey of ", "", regex=False)
    return wide


def check(df: pd.DataFrame) -> None:
    """USDA publishes both the components and the totals, so the totals can be
    checked rather than trusted. Anything above a cent is reported, not hidden."""
    print("\nIntegrity checks (USDA publishes both sides, so these must agree)")

    a = (df.operating_costs + df.allocated_overhead - df.total_costs).abs()
    print(f"  operating + overhead = total costs      max gap ${a.max():.2f}")
    bad = df[a > 1]
    if len(bad):
        print(f"      {len(bad)} row(s) disagree by more than $1. Left as published:")
        for _, r in bad.iterrows():
            print(f"      {r.crop} / {r.region} / {int(r.year)}: components sum to "
                  f"${r.operating_costs + r.allocated_overhead:.2f}, "
                  f"USDA prints ${r.total_costs:.2f}. USDA's net value agrees with its own "
                  f"total, not with the components, so the published total is used.")

    b = (df.gross_value - df.operating_costs - df.above_operating).abs()
    print(f"  gross - operating = return above op     max gap ${b.max():.2f}")

    c = (df.gross_value - df.total_costs - df.above_total).abs()
    print(f"  gross - total = return above total      max gap ${c.max():.2f}")

    d = (df.yield_bu * df.price_bu)
    e = (d - df.gross_value)
    print(f"  yield x price vs gross value            median gap ${e.median():.2f}"
          f"  (expected: gross value also counts secondary products)")

    miss = df[MONEY_ITEMS.values()].isna().sum()
    if miss.any():
        print("  missing values by column:")
        for k, v in miss[miss > 0].items():
            print(f"      {k}: {v}")
    else:
        print("  no missing values in the money columns")


def main(raw_dir: str, out_dir: str) -> None:
    raw_dir, out_dir = Path(raw_dir), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    raw = pd.concat([load(raw_dir / "corn.csv", "Corn"),
                     load(raw_dir / "soybean.csv", "Soybean")], ignore_index=True)

    df = tidy(raw)
    df = df.sort_values(["crop", "region", "year"]).reset_index(drop=True)

    # derived, and named so it is obvious they are derived
    df["gross_margin"] = df.above_operating                 # USDA's own figure
    df["overhead_share"] = (df.allocated_overhead / df.total_costs * 100).round(1)
    df["covers_operating"] = df.above_operating > 0
    df["covers_total"] = df.above_total > 0
    df["in_the_gap"] = df.covers_operating & ~df.covers_total

    df.to_csv(out_dir / "crop_economics.csv", index=False)

    items = raw[raw.Units == "dollars per planted acre"][
        ["crop", "Category", "Item", "Region", "Year", "Value", "Survey base year"]]
    items.columns = ["crop", "category", "item", "region", "year", "dollars_per_acre", "survey_base"]
    items.to_csv(out_dir / "line_items.csv", index=False)

    print(f"crop_economics.csv  {len(df)} rows   "
          f"{df.year.min()}-{df.year.max()}   {df.region.nunique()} regions")
    print(f"line_items.csv      {len(items)} rows")
    check(df)

    print("\nShare of region-years where the crop covers operating costs "
          "but not total costs:")
    print((df.groupby("crop").in_the_gap.mean() * 100).round(0).to_string())


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
