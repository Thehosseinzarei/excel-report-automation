"""Create messy sample sales files (Excel + CSV) for the automation demo.

Real month-end exports are rarely clean, so the samples contain duplicate
rows, inconsistent region/product casing, amounts stored as text with
currency symbols, stray whitespace and a few missing values.

Usage:
    python make_sample_data.py
"""

import numpy as np
import pandas as pd

REGIONS = ["North", "South", "East", "West", "Central"]
PRODUCTS = ["Laptop", "Monitor", "Keyboard", "Mouse", "Docking Station",
            "Headset", "Webcam", "Office Chair"]
REPS = ["A. Virtanen", "M. Laine", "S. Korhonen", "J. Niemi", "L. Saarinen"]


def make_month(month: str, rows: int, rng: np.random.Generator) -> pd.DataFrame:
    df = pd.DataFrame({
        "order_id": [f"{month}-{i:05d}" for i in range(1, rows + 1)],
        "date": pd.to_datetime(
            f"2025-{month}-01") + pd.to_timedelta(
            rng.integers(0, 28, rows), unit="D"),
        "region": rng.choice(REGIONS, rows),
        "product": rng.choice(PRODUCTS, rows),
        "sales_rep": rng.choice(REPS, rows),
        "quantity": rng.integers(1, 12, rows),
        "unit_price": np.round(rng.uniform(15, 450, rows), 2),
    })
    df["revenue"] = (df["quantity"] * df["unit_price"]).round(2)

    # --- Mess it up the way real exports do --------------------------------
    dupes = df.sample(frac=0.03, random_state=1)          # duplicate rows
    df = pd.concat([df, dupes], ignore_index=True)

    mask = rng.random(len(df)) < 0.15                     # casing chaos
    df.loc[mask, "region"] = df.loc[mask, "region"].str.upper()
    mask = rng.random(len(df)) < 0.10
    df.loc[mask, "product"] = " " + df.loc[mask, "product"] + "  "

    # Revenue as text with a currency symbol and thousand separators
    df["revenue"] = df["revenue"].map(lambda v: f"€{v:,.2f}")
    mask = rng.random(len(df)) < 0.02                     # missing reps
    df.loc[mask, "sales_rep"] = np.nan
    return df.sample(frac=1.0, random_state=2).reset_index(drop=True)


def main() -> None:
    rng = np.random.default_rng(7)
    jan = make_month("01", 900, rng)
    feb = make_month("02", 1050, rng)
    mar = make_month("03", 980, rng)

    jan.to_excel("input/sales_2025-01.xlsx", index=False)
    feb.to_csv("input/sales_2025-02.csv", index=False)
    mar.to_excel("input/sales_2025-03.xlsx", index=False)
    print("Wrote input/sales_2025-01.xlsx, sales_2025-02.csv, "
          "sales_2025-03.xlsx")


if __name__ == "__main__":
    main()
