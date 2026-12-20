from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.title = "Data"

# Write headers
ws.append(["ID", "Name", "Score"])

# Write data rows
rows = [
    [1, "Alice", 92],
    [2, "Bob", 85],
    [3, "Charlie", 90]
]
for row in rows:
    ws.append(row)

# Save to disk
wb.save("output.xlsx")
print("Excel workbook saved.")