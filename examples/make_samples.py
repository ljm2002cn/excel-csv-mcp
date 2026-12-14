"""Rebuild the bundled example inputs (fictional data). Run once: python3 examples/make_samples.py"""

import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))


def write_csv(rel, header, rows):
    path = os.path.join(HERE, rel)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(header)
        w.writerows(rows)
    print("wrote", os.path.relpath(path, HERE))


write_csv("merge/inbox/01-january.csv",
          ["Order ID", "Customer", "Amount", "Country"],
          [["1001", "Ada Fields", "120.00", "US"],
           ["1002", "Bo Lin", "80.50", "US"],
           ["1003", "Cy Marsh", "45.00", "GB"]])

write_csv("merge/inbox/02-february.csv",
          ["Order ID", "Amount", "Customer", "Tax", "Country"],
          [["1002", "80.50", "Bo Lin", "4.83", "US"],
           ["1004", "210.00", "Dee Fox", "12.60", "DE"],
           ["1005", "33.25", "Eli Reed", "2.00", "CA"]])

write_csv("merge/inbox/03-march.csv",
          ["Customer", "Order ID", "Country", "Amount"],
          [["Fay Quill", "1006", "US", "99.99"],
           ["Gus Vale", "1007", "AU", "15.10"]])

write_csv("diff/left.csv",
          ["Order ID", "Customer", "Amount", "Country"],
          [["1001", "Ada Fields", "120.00", "US"],
           ["1002", "Bo Lin", "80.50", "US"],
           ["1003", "Cy Marsh", "45.00", "GB"],
           ["1008", "Hana Ito", "66.60", "JP"]])

write_csv("diff/right.csv",
          ["Order ID", "Customer", "Amount", "Country"],
          [["1001", "Ada Fields", "125.00", "US"],
           ["1002", "Bo Lin", "80.50", "CA"],
           ["1003", "Cy Marsh", "45.00", "GB"],
           ["1009", "Ian Cole", "51.00", "US"]])

from openpyxl import Workbook  # noqa: E402

wb = Workbook()
ws = wb.active
ws.title = "Orders"
ws.append(["Order ID", "Customer", "Amount", "Order Date", "Country"])
dirty = [
    [" 1001 ", " Ada Fields\u00a0", " 120.00 ", "2026/1/5", " US "],
    ["1002", "Bo\u200b Lin", "80.50", "13.01.2026", "US"],
    ["1003", "Cy Marsh ", "45", "2026-01-20", " GB"],
    ["1004", "Dee Fox", "210.00", "01/05/2026", "DE"],
    ["1005", "Eli Reed", "33.25", "2026年2月1日", "CA"],
    ["1006", "\u00a0Fay Quill", "99.99", "25.02.2026", "US"],
]
for row in dirty:
    ws.append(row)

ws2 = wb.create_sheet("Summary")
ws2.append(["Metric", "Value"])
ws2.append(["Orders", " 6 "])
ws2.append(["Total", "588.74"])

path = os.path.join(HERE, "clean", "dirty.xlsx")
os.makedirs(os.path.dirname(path), exist_ok=True)
wb.save(path)
print("wrote", os.path.relpath(path, HERE))
