"""
Creates a realistic sample Excel file with multiple sheets for testing.
Run:  python sample_data/create_sample.py
"""

import os
import random
import pandas as pd
from datetime import date, timedelta

random.seed(42)

# ── Sheet 1: Monthly Sales ────────────────────────────────────────────────────
months    = ["Jan","Feb","Mar","Apr","May","Jun",
             "Jul","Aug","Sep","Oct","Nov","Dec"]
products  = ["Laptop","Phone","Tablet","Monitor","Keyboard"]
sales_rows = []
for month in months:
    for product in products:
        sales_rows.append({
            "Month":    month,
            "Product":  product,
            "Units":    random.randint(50, 300),
            "Revenue":  round(random.uniform(5000, 50000), 2),
            "Cost":     round(random.uniform(2000, 30000), 2),
            "Profit":   round(random.uniform(1000, 20000), 2),
        })
df_sales = pd.DataFrame(sales_rows)

# ── Sheet 2: Employee Data ────────────────────────────────────────────────────
departments = ["Engineering","Marketing","Sales","HR","Finance"]
first_names = ["Alice","Bob","Carol","David","Eve","Frank","Grace","Henry"]
last_names  = ["Smith","Johnson","Williams","Brown","Jones","Davis"]
emp_rows    = []
for i in range(1, 31):
    dept  = random.choice(departments)
    start = date(2018, 1, 1) + timedelta(days=random.randint(0, 1800))
    emp_rows.append({
        "ID":          f"EMP{i:03d}",
        "Name":        f"{random.choice(first_names)} {random.choice(last_names)}",
        "Department":  dept,
        "Role":        random.choice(["Junior","Mid","Senior","Lead"]),
        "Salary":      random.randint(40000, 120000),
        "Start Date":  start.strftime("%Y-%m-%d"),
        "Performance": random.choice(["Excellent","Good","Average","Needs Improvement"]),
    })
df_emp = pd.DataFrame(emp_rows)

# ── Sheet 3: Monthly KPIs ─────────────────────────────────────────────────────
kpi_rows = []
for month in months:
    kpi_rows.append({
        "Month":              month,
        "New Customers":      random.randint(100, 500),
        "Churned Customers":  random.randint(10, 80),
        "NPS Score":          round(random.uniform(30, 75), 1),
        "Avg Order Value":    round(random.uniform(80, 250), 2),
        "Support Tickets":    random.randint(50, 300),
        "Resolution Rate %":  round(random.uniform(70, 99), 1),
    })
df_kpi = pd.DataFrame(kpi_rows)

# ── Write to Excel ─────────────────────────────────────────────────────────────
os.makedirs(os.path.dirname(__file__) or ".", exist_ok=True)
out_path = os.path.join(os.path.dirname(__file__), "sample_data.xlsx")

with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
    df_sales.to_excel(writer, sheet_name="Monthly Sales", index=False)
    df_emp.to_excel(  writer, sheet_name="Employees",     index=False)
    df_kpi.to_excel(  writer, sheet_name="KPIs",          index=False)

print(f"[✓] Sample data saved → {out_path}")
print(f"    Sheets: Monthly Sales ({len(df_sales)} rows), "
      f"Employees ({len(df_emp)} rows), KPIs ({len(df_kpi)} rows)")
