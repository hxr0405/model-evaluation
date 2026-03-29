# -*- coding: utf-8 -*-
import zipfile
import xml.etree.ElementTree as ET
import json

filepath = r'C:\Users\29716\Desktop\SOP\公式agent模型评测0225.xlsx'
output_file = r'C:\Users\29716\Desktop\SOP\xlsx_structure.txt'

with zipfile.ZipFile(filepath, 'r') as z:
    ns = {'main': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    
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
    
    result = []
    for i, row in enumerate(rows[:6]):
        cells = row.findall('main:c', ns)
        row_data = {}
        for cell in cells:
            ref = cell.attrib.get('r', '')
            cell_type = cell.attrib.get('t', '')
            v = cell.find('main:v', ns)
            val = v.text if v is not None else ''
            if cell_type == 's' and val:
                idx = int(val)
                if idx < len(shared_strings):
                    val = shared_strings[idx]
            if val:
                row_data[ref] = val[:200]
        result.append(row_data)

with open(output_file, 'w', encoding='utf-8') as f:
    for i, row in enumerate(result):
        f.write(f"=== Row {i+1} ===\n")
        for k, v in row.items():
            f.write(f"  {k}: {v}\n")
        f.write("\n")

print("Done! Output written to", output_file)
