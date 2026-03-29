# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.reader.excel import ExcelReader
import zipfile
import xml.etree.ElementTree as ET

filepath = r'C:\Users\29716\Desktop\SOP\公式agent模型评测0225.xlsx'

# Read using zipfile to extract shared strings and sheet data
with zipfile.ZipFile(filepath, 'r') as z:
    # Get sheet names
    wb_xml = z.read('xl/workbook.xml')
    root = ET.fromstring(wb_xml)
    ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    sheets = root.findall('.//main:sheet', ns)
    print("Sheets:")
    for s in sheets:
        print(f"  - {s.attrib['name']}")
    
    # Read shared strings
    shared_strings = []
    try:
        ss_xml = z.read('xl/sharedStrings.xml')
        ss_root = ET.fromstring(ss_xml)
        for si in ss_root.findall('.//main:si', ns):
            texts = si.findall('.//main:t', ns)
            val = ''.join(t.text or '' for t in texts)
            shared_strings.append(val)
    except:
        pass
    
    # Read first sheet
    sheet_xml = z.read('xl/worksheets/sheet1.xml')
    sheet_root = ET.fromstring(sheet_xml)
    
    rows = sheet_root.findall('.//main:row', ns)
    print(f"\nTotal rows in sheet1: {len(rows)}")
    
    # Print first 5 rows
    for i, row in enumerate(rows[:5]):
        cells = row.findall('main:c', ns)
        row_data = []
        for cell in cells:
            ref = cell.attrib.get('r', '')
            cell_type = cell.attrib.get('t', '')
            v = cell.find('main:v', ns)
            val = v.text if v is not None else ''
            if cell_type == 's' and val:
                idx = int(val)
                if idx < len(shared_strings):
                    val = shared_strings[idx]
            row_data.append(f"{ref}={val}")
        print(f"Row {i+1}: {row_data}")
