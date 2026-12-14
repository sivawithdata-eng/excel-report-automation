"""Generates DUMMY branch sales Excel files (fake data) for the demo."""
import random, datetime
import pandas as pd
random.seed(11)
products = {"Notebook": 45, "Pen Pack": 60, "Geometry Box": 120, "School Bag": 650, "Water Bottle": 180}
for branch in ["Chennai", "Coimbatore", "Madurai"]:
    rows = []
    d = datetime.date(2026, 1, 1)
    for _ in range(60):
        d += datetime.timedelta(days=random.randint(0, 2))
        p = random.choice(list(products))
        qty = random.randint(1, 25)
        rows.append({"Date": d, "Product": p, "Qty": qty, "Unit Price": products[p]})
    pd.DataFrame(rows).to_excel(f"sample_input/sales_{branch.lower()}.xlsx", index=False)
print("Sample files created in sample_input/")
