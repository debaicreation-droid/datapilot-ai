"""Generate a realistic multi-sheet Excel demo workbook for testing DataPilot AI."""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path
import random

import pandas as pd


def generate_demo_workbook(output_path: str | Path | None = None) -> Path:
    rng = random.Random(42)
    path = Path(output_path) if output_path else Path(__file__).parent / "DataPilot_Demo_Sales.xlsx"
    path.parent.mkdir(parents=True, exist_ok=True)

    regions = ["North America", "Europe", "APAC", "LATAM"]
    categories = ["Cloud Platform", "Analytics Suite", "Enterprise Support", "AI Add-ons"]
    employees = [
        ("Aarav Mehta", "Enterprise West"),
        ("Maya Lin", "APAC Growth"),
        ("Daniel Brooks", "NA Core"),
        ("Sofia Rossi", "EMEA Strategic"),
        ("Liam O'Connor", "EMEA Core"),
        ("Priya Nair", "APAC Enterprise"),
        ("Lucas Silva", "LATAM Expansion"),
        ("Hannah Kim", "NA Strategic"),
    ]
    products = [
        "DataPilot Pro", "Insight Engine", "AutoDeck Studio", "SmartSheets BI",
        "Forecast Core", "Audit Shield", "Executive Hub", "Query Copilot",
        "StreamSync", "KPI Vault", "MetricFlow", "VisionPack",
    ]

    start = date(2026, 1, 1)
    rows = []
    for i in range(1, 241):
        order_dt = start + timedelta(days=rng.randint(0, 330))
        region = rng.choice(regions)
        cat = rng.choice(categories)
        emp, team = rng.choice(employees)
        prod = rng.choice(products)
        qty = rng.randint(1, 20)
        unit_price = rng.choice([450, 750, 1200, 1850, 2600])
        # Intentional realistic regional boost for North America / Europe
        factor = 1.25 if region == "North America" else (1.05 if region == "Europe" else 0.85)
        revenue = round(qty * unit_price * factor, 2)
        target = round(revenue * rng.uniform(0.88, 1.18), 2)
        cost = round(revenue * rng.uniform(0.42, 0.68), 2)
        rows.append(
            {
                "Order_ID": f"ORD-{1000 + i}",
                "Order_Date": order_dt,
                "Region": region,
                "Category": cat,
                "Product": prod,
                "Sales_Rep": emp,
                "Team": team,
                "Quantity": qty,
                "Unit_Price": unit_price,
                "Revenue": revenue,
                "Target": target,
                "Cost": cost,
                "Status": rng.choices(["Closed Won", "Renewed", "Expansion"], weights=[60, 25, 15])[0],
            }
        )

    # Inject a few realistic quality issues (duplicates, missing values, outlier)
    rows.append(dict(rows[5]))
    rows.append(dict(rows[12]))
    rows[20]["Region"] = None
    rows[35]["Cost"] = None
    rows[50]["Sales_Rep"] = None
    rows[77]["Revenue"] = 185000.0  # Statistical anomaly
    rows[77]["Target"] = 95000.0

    sales_df = pd.DataFrame(rows)
    targets_summary = pd.DataFrame(
        [
            {"Region": "North America", "Annual_Target": 650000, "Headcount": 12},
            {"Region": "Europe", "Annual_Target": 480000, "Headcount": 9},
            {"Region": "APAC", "Annual_Target": 390000, "Headcount": 8},
            {"Region": "LATAM", "Annual_Target": 240000, "Headcount": 5},
        ]
    )

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        sales_df.to_excel(writer, sheet_name="Sales Data", index=False)
        targets_summary.to_excel(writer, sheet_name="Regional Targets", index=False)

    return path


if __name__ == "__main__":
    out = generate_demo_workbook()
    print(f"Generated demo workbook: {out}")
