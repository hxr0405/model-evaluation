import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\29716\Desktop\SOP\公式agent模型评测0225.xlsx', data_only=True)
print("Sheet names:", wb.sheetnames)

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    print(f"\n=== Sheet: {sheet_name} ===")
    print(f"Rows: {ws.max_row}, Cols: {ws.max_column}")
    
    # Print header row
    headers = []
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        headers.append(str(val) if val else "")
    print("Headers:", headers)
    
    # Print first 3 data rows
    for row in range(2, min(5, ws.max_row + 1)):
        row_data = {}
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=row, column=col).value
            if val is not None:
                row_data[headers[col-1]] = str(val)[:100]
        print(f"Row {row}: {row_data}")
