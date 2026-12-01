"""
Demand & Purchase Planning — Synthetic Data Generator
Julia Mosina · 2026

Same consumer-electronics producer as the other procurement cases: set-top boxes,
two models (HD and 4K). Monthly sales 2018-2020 with seasonality (Q4 retail and
operator campaigns), HD declining and 4K growing. Plus the planning master data
for the components of one box (bill of materials).

Output (data/):
    sales_history.csv   month, model, units
    components.csv      BOM item, used in, supplier, unit cost, lead time, MOQ, order multiple,
                        stock on hand 1 Jan 2021, open purchase orders
"""
import os

import numpy as np
import pandas as pd

RNG = np.random.default_rng(11)
OUT = os.path.join(os.path.dirname(__file__), "..", "data")
os.makedirs(OUT, exist_ok=True)

SEASON = np.array([0.80, 0.78, 0.88, 0.90, 0.94, 0.88, 0.84, 0.94, 1.05, 1.15, 1.36, 1.48])
SEASON = SEASON / SEASON.mean()
ANNUAL = {"HD": [300_000, 275_000, 250_000], "4K": [230_000, 290_000, 350_000]}

rows = []
for model, years in ANNUAL.items():
    for yi, (year, total) in enumerate(zip((2018, 2019, 2020), years)):
        # smooth trend inside the year towards next year's level
        nxt = years[yi + 1] if yi < 2 else total + (total - years[yi - 1])
        monthly_base = np.linspace(total, nxt, 13)[:12] / 12
        units = monthly_base * SEASON * RNG.normal(1, 0.05, 12)
        units = units / units.sum() * total * RNG.uniform(0.98, 1.02)
        for m in range(12):
            rows.append((f"{year}-{m + 1:02d}", model, int(round(units[m], -2))))
sales = pd.DataFrame(rows, columns=["month", "model", "units"])
sales.to_csv(os.path.join(OUT, "sales_history.csv"), index=False)

# item, description, used_in (HD / 4K / Both), supplier, unit_cost_eur, lead_time_weeks, moq, multiple, on_hand, open_po_qty, open_po_month
COMP = [
    ("C-PCBA-HD", "Main board PCBA, HD", "HD", "Supplier A (EMS)", 7.90, 8, 5000, 1000, 24000, 20000, 1),
    ("C-PCBA-4K", "Main board PCBA, 4K", "4K", "Supplier A (EMS)", 9.80, 8, 5000, 1000, 30000, 30000, 1),
    ("C-SOC-HD", "SoC chipset, HD", "HD", "Supplier D (Chipset)", 6.50, 16, 10000, 5000, 45000, 40000, 2),
    ("C-SOC-4K", "SoC chipset, 4K", "4K", "Supplier D (Chipset)", 9.00, 16, 10000, 5000, 60000, 60000, 2),
    ("C-PSU", "Power adapter 12V", "Both", "Supplier C (Power)", 2.10, 6, 10000, 2000, 50000, 40000, 1),
    ("C-RCU", "Remote control", "Both", "Supplier I (Remotes)", 1.40, 6, 10000, 2000, 45000, 60000, 1),
    ("C-ENC-HD", "Plastic enclosure, HD", "HD", "Supplier F (Plastics)", 1.10, 5, 5000, 1000, 20000, 25000, 1),
    ("C-ENC-4K", "Plastic enclosure, 4K", "4K", "Supplier F (Plastics)", 1.30, 5, 5000, 1000, 28000, 35000, 1),
    ("C-HDMI", "HDMI cable 1.5 m", "Both", "Supplier B (Cables)", 0.55, 5, 20000, 5000, 60000, 40000, 1),
    ("C-PKG", "Retail box + insert", "Both", "Supplier H (Packaging)", 0.45, 3, 10000, 2000, 40000, 40000, 1),
]
comp = pd.DataFrame(COMP, columns=["item", "description", "used_in", "supplier", "unit_cost_eur",
                                   "lead_time_weeks", "moq", "order_multiple", "on_hand_jan", "open_po_qty",
                                   "open_po_month"])
comp.to_csv(os.path.join(OUT, "components.csv"), index=False)
print(sales.groupby([sales.month.str[:4], "model"]).units.sum().unstack())
