import random
from datetime import date, timedelta
from openpyxl import Workbook

products = {
    "Cament (bag)": 150000,
    "Brick (1000 pcs)": 3500000,
    "Reber (kg)": 45000,
    "Gypsum (bag)": 90000,
    "Sand (ton)": 600000,
    "Tile (m2)": 400000,
}
customers = ["Ali", "Sara", "Rebin", "Shilan"]

wb = Workbook()
ws = wb.active
ws.append(["date", "customer", "product", "qty", "price", "paid"])

for i in range(100):
    day = date(2026, 1, 1) + timedelta(days=random.randint(0, 350))
    product = random.choice(list(products))
    ws.append([
        day,
        random.choice(customers),
        product,
        random.randint(1, 50),
        products[product],
        random.choice(["yes", "yes", "no"]),
    ])
    
ws.column_dimensions["A"].width = 15
ws.column_dimensions["C"].width = 20
wb.save("sales.xlsx")
print("sales.xlsx created")