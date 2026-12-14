import openpyxl
from openpyxl import Workbook, load_workbook

wb = Workbook()
ws = wb.active
ws.title = "Raw_sales"

data = [['order_id', 'date', 'customer', 'product', 'qty', 'price'],
        [1, '2026-12-01', 'donna', 'FENTY lipgloss', 2, 20000],
        [2, '2026/12/02', 'shully', 'rare BEAUTY lipStick', 3, 35000],
        [3, "DEC 03 2026", 'ANDY', 'BR540 perfume', 1, 120000],
        [1, '2026-12-01', 'donna', 'FENTY lipgloss', 2, 20000],
        [4, 'DEC 03 2026', 'micheala', 'burberry her', 1,'N60500'],
        [5, '2026-12-04', 'joliE', 'Dior lip glow', 1, 'N12720'],
        [2, 'Dec 04 2026', 'shully', 'prada ppaaradoxe', 1, None],
        [6, '2026-12-04', ' maxwell', 'YSL libre', 4, None],
        [7, '2026-12-05', 'angie', 'rhode creammmm blush', 5, 10000],
        [8, '2026-12-03', 'drew', 'khamrah lattaffa', 1, 25200],
        [9, '2026-12-05', 'tore', 'fenty foundation', 3, 75500],
        [10, '2026-12-05', 'bamidele', 'rhode peptide lip', 1, 'N3500'],
        [11, '2026-12-06', 'ekanem', 'HUDABEAUTY  EASY BA KE', 1, 15600],
        [12, '2026-12-06', 'divine', 'fenty gloss', 1, None],
        [13, '2026-12-07', 'ogechi', 'YSL libre', 1, 80000],
        [14, '2026-12-07', 'mildred', 'Fenty Lip Gloss', 3, 20000],
        [7, '2026-12-05', 'angie', 'rhode creammmm blush', 5, 10000],
        [7, '2026-12-05', 'angie', 'rhode creammmm blush', 5, 10000],
        [8, '2026-12-03', 'drew', 'khamrah lattaffa', 1, 25200],
        [15, "DEC 03 2026", 'WILSON', 'BR540PErfume', 0, 120000],
        [12, '2026-12-06', 'divine', 'fenty gloss', 1, None],
        [16, 'Dec 08 2026', 'shully', 'prada paradoxe', 1, 98500],
        [17, '2026-12-07', 'ogechi', 'RHODE cream BLUSH', 3, None],
        [18, '2026-12-07', 'donna', 'dior lipglows', 2, None],
        [19, '2026-12-04', 'joliE', 'khamarah lattafa', 2, 'N25200'],
        ]

for row in data:
    ws.append(row)

wb.save('messy_sales.xlsx')
print("messy_sales.xlsx printed successfully in openpyxl")