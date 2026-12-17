from datetime import datetime
from pathlib import Path

from openpyxl import Workbook


for name, dates in (
    ("demo-1.xlsx", (datetime(2026, 1, 15, 9), "28.02.2026")),
    ("demo-2.xlsx", ("2026-01-15", "2026-06-12")),
):
    workbook = Workbook()
    workbook.active.append(["Dato"])
    for value in dates:
        workbook.active.append([value])
    path = Path(__file__).resolve().parent / name
    workbook.save(path)
    print(path)
