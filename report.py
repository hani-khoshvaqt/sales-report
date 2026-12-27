from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference

ws = load_workbook("sales.xlsx").active


monthly = defaultdict(int)
products = defaultdict(int)
debts = defaultdict(int)

for day, customer, product, qty, price, paid in ws.iter_rows(min_row=2, values_only=True):
    total = qty * price
    monthly[day.strftime("%Y-%m")] += total
    products[product] += total
    if paid == "no":
        debts[customer] += total
        
report = Workbook()
report.remove(report.active)


def add_sheet(title, header, rows):
    sheet = report.create_sheet(title)
    sheet.append(header)
    for name, amount in rows:
        sheet.append([name, amount])
        sheet.cell(sheet.max_row, 2).number_format = "#,##0"
    sheet.column_dimensions["A"].width = 20
    sheet.column_dimensions["B"].width = 18
    
    
def by_amount(data):
    return sorted(data.items(), key=lambda item: item[1], reverse=True)


add_sheet("Monthly", ["month", "sales"], sorted(monthly.items()))
add_sheet("Products", ["product", "sales"], by_amount(products))
add_sheet("Debts", ["customer", "debt"], by_amount(debts))

sheet = report["Monthly"]
chart = BarChart()
chart.title = "Monthly sales"
chart.add_data(Reference(sheet, min_col=2, min_row=1, max_row=sheet.max_row), titles_from_data=True)
chart.set_categories(Reference(sheet, min_col=1, min_row=2, max_row=sheet.max_row))
chart.legend = None
chart.width = 22
chart.x_axis.delete = False
chart.y_axis.delete = False
sheet.add_chart(chart, "D2")

report.save("report.xlsx")
print("report.xlsx created with chart")