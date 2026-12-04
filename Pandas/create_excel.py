from openpyxl import Workbook

# Create a workbook
wb = Workbook()

# Select the active sheet
ws = wb.active

# Rename the sheet
# ws.title = "Students"

# Add column headings
ws.append(["Name", "Age", "City", "Salary"])

# Add data
ws.append(["Amit",25,"patna",70000])
ws.append(["Akash",30,"Lucknow",80000])
ws.append(["Aman",35,"Delhi",75000])
ws.append(["Manish",28,"Jaipur",72000])
ws.append(["peeyush",32,"Ranchi",78000])

# Save Excel file
wb.save("dummy_data_excel.xlsx")

print("Excel file created successfully!")