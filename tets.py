import os
from openpyxl import load_workbook, Workbook

input_folder = "generated_spreadsheets"
output_file = "combined_output.xlsx"

# Cells you want to extract
cell1 = "A2"   # example: item
cell2 = "C12"  # example: amount

column1_name = "item"
column2_name = "amount"

# Create output workbook
output_wb = Workbook()
output_ws = output_wb.active
output_ws.title = "Combined Data"

# Write header
output_ws.append([column1_name, column2_name])

for filename in os.listdir(input_folder):
    if filename.endswith(".xlsx"):
        file_path = os.path.join(input_folder, filename)

        try:
            workbook = load_workbook(file_path, data_only=True, read_only=True)
            sheet = workbook.active  # first sheet

            val1 = sheet[cell1].value
            val2 = sheet[cell2].value
            print(str(val2))
            # total = 0
            # for row in range(2, 12):
            #     val = sheet[f"C{row}"].value
            
            #     if isinstance(val, (int, float)):
            #         total += val
            # print(val)
            output_ws.append([val1, val2])


        except Exception as e:
            print(f"Error processing {filename}: {e}")

# Save final workbook
output_wb.save(output_file)

print("✅ Done! Combined Excel file created:", output_file)