import openpyxl
from openpyxl import Workbook, load_workbook

wb = Workbook()
ws = wb.active

ws.title = "stock_table"

stock_data = [
           ["product", "stock_level", "reorder_level"],
           ["fenty lip gloss", 20, 8],
           ["rare beauty lipstick", 15, 5],
           ["br540 perfume", 3, 5],
           ["burberry her", 7, 4],
           ["dior lip glow", 4, 6],
           ["prada paradoxe", 6, 3],
           ["ysl libre", 12, 5],
           ["rhode cream blush", 18, 8],
           ["khamrah lattafa", 9, 4],
           ["fenty foundation", 4, 5],
           ["rhode peptide lip", 15, 6],
           ["hudabeauty easy bake", 8, 4],
           ["coco chanel", 2, 3]
]

for row in stock_data:
    ws.append(row)

wb.save("stock.xlsx")
print("stock.xlsx saved successfully!")


