from openpyxl import Workbook
import random
import string
import os

# Folder where spreadsheets will be created
output_folder = "generated_spreadsheets"
os.makedirs(output_folder, exist_ok=True)

def random_string():
    length = random.randint(5, 10)
    return ''.join(random.choices(string.ascii_letters + string.digits, k=length))

for i in range(1, 101):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"

    # Headers
    ws["A1"] = "invoice n."
    ws["B1"] = "item"
    ws["C1"] = "amount"
    ws["A2"] = i
    # Generate rows

    for row in range(2, 12):  # Rows 2–11 = 10 entries
        ws.cell(row=row, column=2, value=random_string())
        ws.cell(row=row, column=3, value=round(random.uniform(1, 1000), 2))

    # Add SUM formula at the bottom
    ws["A12"] = "Total"
    ws["C12"] = "=SUM(C2:C11)"

    file_path = os.path.join(output_folder, f"spreadsheet_{i}.xlsx")
    wb.save(file_path)

print("✅ Done! 100 spreadsheets created in:", output_folder)